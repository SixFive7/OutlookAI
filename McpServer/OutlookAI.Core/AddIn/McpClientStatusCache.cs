// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Where the last RegisterAI status reading is kept, so a caller can show it without asking RegisterAI again.</summary>
    public interface IMcpClientStatusStore
    {
        /// <summary>The last reading and when it was taken; false when there is none.</summary>
        bool TryRead(out McpClientStatusReading reading, out DateTime readUtc);

        /// <summary>Keeps <paramref name="reading"/>, taken at <paramref name="readUtc"/>, in place of the last one.</summary>
        void Write(McpClientStatusReading reading, DateTime readUtc);

        /// <summary>Forgets the reading, after a write that may have changed what an app holds.</summary>
        void Forget();
    }

    /// <summary>
    /// The reading in the registry, under <see cref="AddInServerContract.McpClientsKeyPath"/>, shared by
    /// every process of the user: the mail servers of every session, the add-in in Outlook, setup's
    /// helper. Never throws.
    /// </summary>
    public class RegistryMcpClientStatusStore : IMcpClientStatusStore
    {
        /// <inheritdoc/>
        public bool TryRead(out McpClientStatusReading reading, out DateTime readUtc)
        {
            reading = null!;
            readUtc = default(DateTime);
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath))
                {
                    if (key == null)
                        return false;
                    if (!DateTime.TryParse(key.GetValue(AddInServerContract.McpClientsStatusReadUtcValueName) as string, CultureInfo.InvariantCulture,
                            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out readUtc))
                        return false;

                    string? problem = McpClientRecord.Blank(key.GetValue(AddInServerContract.McpClientsStatusProblemValueName) as string);
                    string? log = McpClientRecord.Blank(key.GetValue(AddInServerContract.McpClientsStatusLogValueName) as string);
                    RegisterAiDocument? document = null;
                    if (problem == null && !RegisterAiDocument.TryParse(key.GetValue(AddInServerContract.McpClientsStatusDocumentValueName) as string ?? "", out document, out _))
                        return false;

                    reading = new McpClientStatusReading(document, problem == null ? null : new RegisterAiProblem(problem, log));
                    return true;
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return false;
            }
        }

        /// <inheritdoc/>
        public void Write(McpClientStatusReading reading, DateTime readUtc)
        {
            if (reading == null)
                return;
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(AddInServerContract.McpClientsKeyPath))
                {
                    if (key == null)
                        return;
                    key.SetValue(AddInServerContract.McpClientsStatusDocumentValueName, reading.Document?.Text ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientsStatusProblemValueName, reading.Problem ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientsStatusLogValueName, reading.Log == reading.Problem ? "" : reading.Log ?? "", RegistryValueKind.String);
                    // Last, so a reader that comes between the writes finds the older time, not a mix.
                    key.SetValue(AddInServerContract.McpClientsStatusReadUtcValueName,
                        DateTime.SpecifyKind(readUtc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture), RegistryValueKind.String);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client status write: " + ex.Message);
            }
        }

        /// <inheritdoc/>
        public void Forget()
        {
            Invalidate();
        }

        /// <summary>
        /// Forgets the reading, after a pass that may have changed what an app holds, so the next
        /// <c>outlook_health</c> takes a new one rather than showing what was there before the pass.
        /// </summary>
        public static void Invalidate()
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath, writable: true))
                {
                    key?.DeleteValue(AddInServerContract.McpClientsStatusReadUtcValueName, throwOnMissingValue: false);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client status invalidate: " + ex.Message);
            }
        }
    }

    /// <summary>What a caller may show of the last RegisterAI status reading, and whether a new one is being taken.</summary>
    public sealed class McpClientStatusSnapshot
    {
        public McpClientStatusSnapshot(McpClientStatusReading? reading, DateTime? readUtc, bool fresh, bool refreshing)
        {
            Reading = reading;
            ReadUtc = readUtc;
            Fresh = fresh;
            Refreshing = refreshing;
        }

        /// <summary>The reading, when one at most <see cref="McpClientStatusCache.MaxAge"/> old is there; else null.</summary>
        public McpClientStatusReading? Reading { get; }

        /// <summary>When the last reading was taken, fresh or not; null when there is none.</summary>
        public DateTime? ReadUtc { get; }

        /// <summary>Whether <see cref="Reading"/> is at most <see cref="McpClientStatusCache.MaxAge"/> old.</summary>
        public bool Fresh { get; }

        /// <summary>Whether a new reading is being taken in the background.</summary>
        public bool Refreshing { get; }
    }

    /// <summary>
    /// RegisterAI's status reading for a caller that must not wait for it (Q246; decided by the
    /// coordinator under the maintainer's rule, 2026-12-15): <c>outlook_health</c>, which agents call often
    /// and which has a budget of seconds. <see cref="Current"/> never runs RegisterAI. It answers with the
    /// last reading when that is at most <see cref="MaxAge"/> old; otherwise it starts one new reading in
    /// the background and says so, and the caller after it has the answer. OutlookAI Settings, where a person waits for
    /// the answer, use <see cref="Read"/>.
    /// <para>
    /// <b>One reading at a time, across processes, and none during a pass.</b> Every agent session has a mail server
    /// of its own, so the reading is kept where all of them see it (<see cref="IMcpClientStatusStore"/>, the registry
    /// in the product), and a new one is taken under the claim a pass takes too
    /// (<see cref="McpClientReconciler.ClaimName"/>): one that began before a pass can never be kept after it. A
    /// server that cannot get it leaves the reading to the process that did. So RegisterAI and what it starts
    /// run at most about once per <see cref="MaxAge"/>, and only while something asks.
    /// </para>
    /// Never throws.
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
        /// <param name="take">Takes a new reading - RegisterAI's <c>status</c>, in the product.</param>
        /// <param name="utcNow">The clock.</param>
        /// <param name="inBackground">Runs an action off the caller's thread.</param>
        /// <param name="claim">The claim across processes, or null when another process still holds it after the wait.</param>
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

        /// <summary>The product's cache for an install folder: the registry, RegisterAI under it, the thread pool and a named mutex.</summary>
        public static McpClientStatusCache ForInstall(string installDir)
        {
            return new McpClientStatusCache(
                new RegistryMcpClientStatusStore(),
                () => McpClientRegistrar.ReadStatus(installDir, RegisterAiTool.Under(installDir)),
                () => DateTime.UtcNow,
                action => ThreadPool.QueueUserWorkItem(_ => action()),
                wait => ProcessClaim.Take(McpClientReconciler.ClaimName, wait));
        }

        /// <summary>Whether a reading taken at <paramref name="readUtc"/> may still be shown at <paramref name="nowUtc"/>.</summary>
        public static bool IsFresh(DateTime readUtc, DateTime nowUtc)
        {
            // A reading from more than a minute ahead means the clock moved; it is not trusted either.
            return readUtc <= nowUtc.AddMinutes(1) && nowUtc - readUtc <= MaxAge;
        }

        /// <summary>The last reading when it is fresh; otherwise none, and a new one started in the background. Never runs RegisterAI.</summary>
        public McpClientStatusSnapshot Current()
        {
            DateTime now = _utcNow();
            bool have = TryReadStore(out McpClientStatusReading reading, out DateTime readUtc);
            if (have && IsFresh(readUtc, now))
                return new McpClientStatusSnapshot(reading, readUtc, fresh: true, refreshing: false);

            return new McpClientStatusSnapshot(null, have ? readUtc : (DateTime?)null, fresh: false, refreshing: StartTaking());
        }

        /// <summary>
        /// The reading for a person who waits for it: the last one while it is fresh, else a new one, once no pass and no
        /// other reading runs. Runs RegisterAI.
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

        /// <summary>The reading, taken anew unless a fresh one came while the claim was waited for; null without the claim.</summary>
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
