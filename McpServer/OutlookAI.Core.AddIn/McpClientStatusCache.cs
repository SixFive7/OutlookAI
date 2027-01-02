// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Where the last RegisterAI status reading is kept, to show it without asking RegisterAI again.</summary>
    public interface IMcpClientStatusStore
    {
        /// <summary>The last reading and when it was taken; false when there is none.</summary>
        bool TryRead(out McpClientStatusReading reading, out DateTime readUtc);

        /// <summary>Keeps <paramref name="reading"/>, taken at <paramref name="readUtc"/>, in place of the last one.</summary>
        void Write(McpClientStatusReading reading, DateTime readUtc);

        /// <summary>Forgets the reading.</summary>
        void Forget();
    }

    /// <summary>
    /// The reading in the registry, under <see cref="AddInServerContract.McpClientsKeyPath"/>, shared by every process of the user:
    /// the mail servers of every session, the add-in and setup's helper. Never throws.
    /// <para>
    /// It is four values, and a reader takes no claim. So the time goes first and comes back last, and a reader looks at it before and
    /// after the others: the one time at both says that they belong together.
    /// </para>
    /// </summary>
    public class RegistryMcpClientStatusStore : IMcpClientStatusStore
    {
        private readonly IWindowsRegistry _registry;

        /// <summary>The registry of this PC, or another in a test.</summary>
        public RegistryMcpClientStatusStore(IWindowsRegistry? registry = null)
        {
            _registry = registry ?? WindowsRegistry.Live;
        }

        /// <inheritdoc/>
        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc)
        {
            reading = null!;
            string? time = Text(AddInServerContract.McpClientsStatusReadUtcValueName);
            if (!DateTime.TryParse(time, CultureInfo.InvariantCulture,
                    DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out readUtc))
                return false;

            string? problem = McpClientRecord.Blank(Text(AddInServerContract.McpClientsStatusProblemValueName));
            string? log = McpClientRecord.Blank(Text(AddInServerContract.McpClientsStatusLogValueName));
            RegisterAiDocument? document = null;
            if (problem == null && !RegisterAiDocument.TryParse(Text(AddInServerContract.McpClientsStatusDocumentValueName) ?? "", out document, out _))
                return false;
            if (Text(AddInServerContract.McpClientsStatusReadUtcValueName) != time)
                return false;

            reading = new McpClientStatusReading(document, problem == null ? null : new RegisterAiProblem(problem, log));
            return true;
        }

        /// <inheritdoc/>
        public void Write(McpClientStatusReading reading, DateTime readUtc)
        {
            if (reading == null)
                return;
            _ = _registry.TryDelete(AddInServerContract.McpClientsKeyPath, AddInServerContract.McpClientsStatusReadUtcValueName)
                && Write(AddInServerContract.McpClientsStatusDocumentValueName, reading.Document?.Text ?? "")
                && Write(AddInServerContract.McpClientsStatusProblemValueName, reading.Problem ?? "")
                && Write(AddInServerContract.McpClientsStatusLogValueName, reading.Log == reading.Problem ? "" : reading.Log ?? "")
                && Write(AddInServerContract.McpClientsStatusReadUtcValueName, DateTime.SpecifyKind(readUtc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture));
        }

        /// <inheritdoc/>
        public void Forget()
        {
            Invalidate();
        }

        /// <summary>
        /// Forgets the reading, after something that may have changed what an app holds: the next <c>outlook_health</c> then has a new
        /// one taken.
        /// </summary>
        public static void Invalidate()
        {
            WindowsRegistry.Live.TryDelete(AddInServerContract.McpClientsKeyPath, AddInServerContract.McpClientsStatusReadUtcValueName);
        }

        private string? Text(string valueName) => _registry.TryReadText(AddInServerContract.McpClientsKeyPath, valueName);

        private bool Write(string valueName, string value) => _registry.TryWrite(AddInServerContract.McpClientsKeyPath, valueName, value);
    }

    /// <summary>What a caller may show of the last reading, and whether a new one is being taken.</summary>
    public sealed class McpClientStatusSnapshot
    {
        public McpClientStatusSnapshot(McpClientStatusReading? reading, DateTime? readUtc, bool fresh, bool refreshing)
        {
            Reading = reading;
            ReadUtc = readUtc;
            Fresh = fresh;
            Refreshing = refreshing;
        }

        /// <summary>The reading while it is fresh (<see cref="McpClientStatusCache.MaxAge"/>); else null.</summary>
        public McpClientStatusReading? Reading { get; }

        /// <summary>When the last reading was taken, fresh or not; null when there is none.</summary>
        public DateTime? ReadUtc { get; }

        /// <summary>Whether there is a fresh reading.</summary>
        public bool Fresh { get; }

        /// <summary>Whether a new reading is being taken in the background.</summary>
        public bool Refreshing { get; }
    }

    /// <summary>
    /// RegisterAI's status reading for a caller that must not wait for it: <c>outlook_health</c>, which agents call often and which
    /// has a budget of seconds. <see cref="Current"/> never waits for RegisterAI: it gives the last reading while that is at most
    /// <see cref="MaxAge"/> old, and otherwise starts a new one in the background and says so. OutlookAI Settings, where a person
    /// waits for the answer, uses <see cref="Read"/>. Never throws.
    /// <para>
    /// <b>One reading at a time over all processes, and none during a pass.</b> Every agent session has a mail server of its own, so
    /// the reading is kept where all of them see it, and a new one is taken under the claim that a pass takes too
    /// (<see cref="McpClientReconciler.ClaimName"/>): a reading that began before a pass is never kept after it. So RegisterAI runs
    /// for this at most about once in <see cref="MaxAge"/>, and only while something asks.
    /// </para>
    /// </summary>
    public sealed class McpClientStatusCache
    {
        /// <summary>How old a reading may be and still be shown.</summary>
        public static readonly TimeSpan MaxAge = TimeSpan.FromMinutes(10);

        private readonly IMcpClientStatusStore _store;
        private readonly Func<McpClientStatusReading> _take;
        private readonly Func<DateTime> _utcNow;
        private readonly Action<Action> _inBackground;
        private readonly Func<TimeSpan, IDisposable?> _claim;
        private int _taking;

        /// <param name="store">Where the reading is kept.</param>
        /// <param name="take">Takes a new reading: RegisterAI's <c>status</c>.</param>
        /// <param name="utcNow">The clock.</param>
        /// <param name="inBackground">Runs an action off the caller's thread.</param>
        /// <param name="claim">The claim over all processes, or null when another process still holds it after the wait.</param>
        public McpClientStatusCache(
            IMcpClientStatusStore store,
            Func<McpClientStatusReading> take,
            Func<DateTime> utcNow,
            Action<Action> inBackground,
            Func<TimeSpan, IDisposable?> claim)
        {
            _store = store;
            _take = take;
            _utcNow = utcNow;
            _inBackground = inBackground;
            _claim = claim;
        }

        /// <summary>The cache for an install folder: the registry, the RegisterAI in it, the thread pool and a named mutex.</summary>
        public static McpClientStatusCache ForInstall(string installDir)
        {
            return new McpClientStatusCache(
                new RegistryMcpClientStatusStore(),
                () => McpClientRegistrar.ReadStatus(installDir, RegisterAiTool.Under(installDir)),
                () => DateTime.UtcNow,
                action => ThreadPool.QueueUserWorkItem(_ => action()),
                wait => ProcessClaim.Take(McpClientReconciler.ClaimName, wait));
        }

        /// <summary>Whether a reading taken at <paramref name="readUtc"/> may be shown at <paramref name="nowUtc"/>.</summary>
        public static bool IsFresh(DateTime readUtc, DateTime nowUtc)
        {
            // A reading from more than a minute ahead means that the clock was set back, and its age is not known.
            return readUtc <= nowUtc.AddMinutes(1) && nowUtc - readUtc <= MaxAge;
        }

        /// <summary>
        /// The last reading while it is fresh; otherwise none, with a new one started in the background. Never waits for RegisterAI.
        /// </summary>
        public McpClientStatusSnapshot Current()
        {
            DateTime now = _utcNow();
            bool have = TryReadStore(out McpClientStatusReading reading, out DateTime readUtc);
            if (have && IsFresh(readUtc, now))
                return new McpClientStatusSnapshot(reading, readUtc, fresh: true, refreshing: false);

            return new McpClientStatusSnapshot(null, have ? readUtc : (DateTime?)null, fresh: false, refreshing: StartTaking());
        }

        /// <summary>
        /// The reading for a person who waits for it: the last one while it is fresh, else a new one, once no pass and no other
        /// reading runs.
        /// </summary>
        public McpClientStatusReading Read()
        {
            try
            {
                return Take(McpClientReconciler.ClaimWait)
                    ?? new McpClientStatusReading(null, new RegisterAiProblem("another OutlookAI process is still busy with the AI apps"));
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return new McpClientStatusReading(null, new RegisterAiProblem(ex.Message.TrimEnd('.')));
            }
        }

        private bool StartTaking()
        {
            if (Interlocked.CompareExchange(ref _taking, 1, 0) != 0)
                return true;
            try
            {
                _inBackground(TakeInBackground);
                return true;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status start: " + ex.Message);
                Interlocked.Exchange(ref _taking, 0);
                return false;
            }
        }

        private void TakeInBackground()
        {
            try
            {
                // While another process has the claim, the next caller finds what that one leaves.
                Take(TimeSpan.Zero);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status reading: " + ex.Message);
            }
            finally
            {
                Interlocked.Exchange(ref _taking, 0);
            }
        }

        /// <summary>The last reading if a fresh one came while the claim was waited for, else a new one; null without the claim.</summary>
        private McpClientStatusReading? Take(TimeSpan wait)
        {
            using (IDisposable? claim = _claim(wait))
            {
                if (claim == null)
                    return null;
                if (TryReadStore(out McpClientStatusReading kept, out DateTime readUtc) && IsFresh(readUtc, _utcNow()))
                    return kept;

                McpClientStatusReading reading = _take();
                _store.Write(reading, _utcNow());
                return reading;
            }
        }

        private bool TryReadStore(out McpClientStatusReading reading, out DateTime readUtc)
        {
            try
            {
                return _store.TryRead(out reading, out readUtc);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status read: " + ex.Message);
                reading = null!;
                readUtc = default(DateTime);
                return false;
            }
        }
    }
}
