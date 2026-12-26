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

        /// <summary>
        /// The entry in <paramref name="client"/> as it read when a register last left one of its settings as
        /// it was, or null when the last one took. An Outlook start does not make the same register again
        /// (<see cref="McpClientReconciler"/>).
        /// </summary>
        string? ReadNotTaken(string client);

        /// <summary>Keeps that for <paramref name="client"/>, or with null forgets it.</summary>
        void WriteNotTaken(string client, string? entry);
    }

    /// <summary>
    /// The reading in the registry, under <see cref="AddInServerContract.McpClientsKeyPath"/>, shared by
    /// every process of the user: the mail servers of every session, the add-in in Outlook, setup's
    /// helper. Never throws.
    /// </summary>
    public sealed class RegistryMcpClientStatusStore : IMcpClientStatusStore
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

                    bool answered = key.GetValue(AddInServerContract.McpClientsStatusAnsweredValueName) is int a && a != 0;
                    string? problem = Blank(key.GetValue(AddInServerContract.McpClientsStatusProblemValueName) as string);
                    string registerAi = key.GetValue(AddInServerContract.McpClientsStatusRegisterAiValueName) as string ?? "";
                    string? version = Blank(key.GetValue(AddInServerContract.McpClientsStatusVersionValueName) as string);
                    bool takes = key.GetValue(AddInServerContract.McpClientsStatusTakesOptionsValueName) is int o && o != 0;
                    var readings = new List<McpClientReading>();
                    foreach (string client in McpClients.All)
                    {
                        using (RegistryKey? c = key.OpenSubKey(client))
                        {
                            string state = c?.GetValue(AddInServerContract.McpClientStatusStateValueName) as string ?? "unknown";
                            string advice = c?.GetValue(AddInServerContract.McpClientStatusAdviceValueName) as string ?? "";
                            readings.Add(new McpClientReading(
                                client,
                                state.Length == 0 ? "unknown" : state,
                                Blank(c?.GetValue(AddInServerContract.McpClientStatusCommandValueName) as string),
                                Blank(c?.GetValue(AddInServerContract.McpClientStatusResolvesToValueName) as string),
                                Blank(c?.GetValue(AddInServerContract.McpClientStatusClientPathValueName) as string),
                                null,
                                Blank(c?.GetValue(AddInServerContract.McpClientStatusErrorValueName) as string),
                                advice.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries),
                                Blank(c?.GetValue(AddInServerContract.McpClientStatusToolApprovalValueName) as string)));
                        }
                    }

                    reading = new McpClientStatusReading(registerAi, answered, problem, readings, version, takes);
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
                    foreach (string client in McpClients.All)
                    {
                        McpClientReading? r = reading.For(client);
                        using (RegistryKey? c = key.CreateSubKey(client))
                        {
                            if (c == null)
                                continue;
                            c.SetValue(AddInServerContract.McpClientStatusStateValueName, r?.State ?? "unknown", RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusCommandValueName, r?.Command ?? "", RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusResolvesToValueName, r?.ResolvesTo ?? "", RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusClientPathValueName, r?.ClientPath ?? "", RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusErrorValueName, r?.Error ?? "", RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusAdviceValueName, r == null ? "" : string.Join(";", r.AdviceCodes), RegistryValueKind.String);
                            c.SetValue(AddInServerContract.McpClientStatusToolApprovalValueName, r?.ToolApproval ?? "", RegistryValueKind.String);
                        }
                    }

                    key.SetValue(AddInServerContract.McpClientsStatusAnsweredValueName, reading.Answered ? 1 : 0, RegistryValueKind.DWord);
                    key.SetValue(AddInServerContract.McpClientsStatusProblemValueName, reading.Problem ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientsStatusRegisterAiValueName, reading.RegisterAi ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientsStatusVersionValueName, reading.Version ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientsStatusTakesOptionsValueName, reading.TakesOptions ? 1 : 0, RegistryValueKind.DWord);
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

        /// <inheritdoc/>
        public string? ReadNotTaken(string client)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client))
                    return Blank(key?.GetValue(AddInServerContract.McpClientSettingsNotTakenValueName) as string);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }

        /// <inheritdoc/>
        public void WriteNotTaken(string client, string? entry)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client))
                {
                    if (entry == null)
                        key?.DeleteValue(AddInServerContract.McpClientSettingsNotTakenValueName, throwOnMissingValue: false);
                    else
                        key?.SetValue(AddInServerContract.McpClientSettingsNotTakenValueName, entry, RegistryValueKind.String);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings not taken: " + ex.Message);
            }
        }

        private static string? Blank(string? value)
        {
            return string.IsNullOrEmpty(value) ? null : value;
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
    /// the background and says so, and the caller after it has the answer.
    /// <para>
    /// <b>One reading at a time, across processes.</b> Every agent session has a mail server of its own,
    /// so the reading is kept where all of them see it (<see cref="IMcpClientStatusStore"/>, the registry
    /// in the product), and a new one is taken under a claim only one process holds at a time; a process
    /// that cannot get it leaves the reading to the one that did. So RegisterAI and Codex's command line
    /// run at most about once per <see cref="MaxAge"/>, and only while something asks.
    /// </para>
    /// Never throws.
    /// </summary>
    public sealed class McpClientStatusCache
    {
        /// <summary>How old a reading may be and still be shown.</summary>
        public static readonly TimeSpan MaxAge = TimeSpan.FromMinutes(10);

        /// <summary>The name of the claim every process of the user shares, in the product.</summary>
        public const string ClaimName = @"Local\OutlookAI.RegisterAiStatusReading";

        private readonly IMcpClientStatusStore _store;
        private readonly Func<McpClientStatusReading> _take;
        private readonly Func<DateTime> _utcNow;
        private readonly Action<Action> _inBackground;
        private readonly Func<IDisposable?> _tryClaim;
        private int _taking;

        /// <param name="store">Where the reading is kept.</param>
        /// <param name="take">Takes a new reading - RegisterAI's <c>status</c>, in the product.</param>
        /// <param name="utcNow">The clock.</param>
        /// <param name="inBackground">Runs an action off the caller's thread.</param>
        /// <param name="tryClaim">The claim across processes, or null when another process holds it.</param>
        public McpClientStatusCache(
            IMcpClientStatusStore store,
            Func<McpClientStatusReading> take,
            Func<DateTime> utcNow,
            Action<Action> inBackground,
            Func<IDisposable?> tryClaim)
        {
            _store = store;
            _take = take;
            _utcNow = utcNow;
            _inBackground = inBackground;
            _tryClaim = tryClaim;
        }

        /// <summary>The product's cache for an install folder: the registry, RegisterAI under it, the thread pool and a named mutex.</summary>
        public static McpClientStatusCache ForInstall(string installDir)
        {
            return new McpClientStatusCache(
                new RegistryMcpClientStatusStore(),
                () => McpClientRegistrar.ReadStatus(installDir, RegisterAiTool.Under(installDir)),
                () => DateTime.UtcNow,
                action => ThreadPool.QueueUserWorkItem(_ => action()),
                ClaimAcrossProcesses);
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

        private bool StartTaking()
        {
            if (Interlocked.CompareExchange(ref _taking, 1, 0) != 0)
                return true;
            try
            {
                _inBackground(Take);
                return true;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status start: " + ex.Message);
                Interlocked.Exchange(ref _taking, 0);
                return false;
            }
        }

        private void Take()
        {
            try
            {
                using (IDisposable? claim = _tryClaim())
                {
                    // Another process is taking one; the next caller finds its reading.
                    if (claim == null)
                        return;

                    // Taken by another process while this one waited for the thread pool.
                    if (TryReadStore(out McpClientStatusReading _, out DateTime readUtc) && IsFresh(readUtc, _utcNow()))
                        return;

                    McpClientStatusReading reading = _take();
                    _store.Write(reading, _utcNow());
                }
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

        /// <summary>The claim the product's processes share: a named mutex, held by the thread that takes the reading.</summary>
        private static IDisposable? ClaimAcrossProcesses()
        {
            var mutex = new Mutex(false, ClaimName);
            bool owned;
            try
            {
                owned = mutex.WaitOne(0);
            }
            catch (AbandonedMutexException)
            {
                // A process that held it ended without letting go; the claim is this one's now.
                owned = true;
            }

            if (!owned)
            {
                mutex.Dispose();
                return null;
            }

            return new MutexClaim(mutex);
        }

        private sealed class MutexClaim : IDisposable
        {
            private Mutex? _mutex;

            public MutexClaim(Mutex mutex)
            {
                _mutex = mutex;
            }

            public void Dispose()
            {
                Mutex? mutex = Interlocked.Exchange(ref _mutex, null);
                if (mutex == null)
                    return;
                try
                {
                    mutex.ReleaseMutex();
                }
                catch (ApplicationException)
                {
                    // Not owned by this thread any more; nothing to give back.
                }

                mutex.Dispose();
            }
        }
    }
}
