using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one reconcile does about one app.</summary>
    public enum McpClientStep
    {
        /// <summary>No write: the entry is as the settings ask, or it is not OutlookAI's to change.</summary>
        Nothing,

        /// <summary><c>register</c>: the entry is absent, or ours naming another file.</summary>
        Register,

        /// <summary><c>register</c> on an entry that is this install's already, for its settings beside the command alone.</summary>
        UpdateSettings,

        /// <summary><c>unregister</c>: an entry of ours is there and the settings keep the app out.</summary>
        Unregister,
    }

    /// <summary>One reconcile: what each app came to, and RegisterAI's reading it started from.</summary>
    public sealed class McpClientReconcileResult
    {
        public McpClientReconcileResult(IReadOnlyDictionary<string, McpClientPassReport> reports, McpClientStatusReading reading, int writes)
        {
            Reports = reports;
            Reading = reading;
            Writes = writes;
        }

        /// <summary>One report per app, by RegisterAI's id for it.</summary>
        public IReadOnlyDictionary<string, McpClientPassReport> Reports { get; }

        /// <summary>RegisterAI's reading before any write.</summary>
        public McpClientStatusReading Reading { get; }

        /// <summary>How many RegisterAI runs wrote, or tried to.</summary>
        public int Writes { get; }
    }

    /// <summary>
    /// KEEPING EVERY APP AS OUTLOOKAI SETTINGS SAY (the maintainer's answer of 2026-12-15 to Q250 and Q252,
    /// in his words: <i>"I want registration (if enabled in the browserai settings and by default it is)
    /// to make sure the registration is re-done if need be on every install, update and launch so that it
    /// follows the settings as set in browserai. Communicate to outlookai that I want it to function there
    /// the same way."</i>). The one reconcile setup's helper runs at install and update, the add-in at
    /// every Outlook start and OutlookAI Settings when a setting changes; the uninstaller runs it with
    /// every app kept out.
    /// <para>
    /// <b>Read first, write only where an entry differs.</b> One RegisterAI <c>status</c> run reads both
    /// apps, judged by the install folder alone; then each app gets at most one write, and only where its
    /// entry differs from the settings (<see cref="Plan"/>). A machine already as the settings say costs
    /// that one read and nothing else - measured 2026-12-15, about 0.2 s with only Claude Code looked at,
    /// 0.7 to 0.9 s with Codex found, whose <c>codex mcp list</c> is most of it - and a second reconcile
    /// right after the first writes nothing.
    /// </para>
    /// <para>
    /// <b>RegisterAI's rules stand.</b> An entry OutlookAI did not write is never touched, whatever the
    /// settings say, and neither is a configuration that could not be read. Registering needs the mail
    /// server on disk and a runtime it starts on; removing needs neither. The settings beside the command -
    /// whether the app asks before OutlookAI's tools, and Codex's two timeouts - go only to a RegisterAI that
    /// takes them, and only what the entry needs (<see cref="RegisterAiOptions"/>). The question is the same
    /// for every app, so an app follows by itself once the RegisterAI OutlookAI carries handles it.
    /// </para>
    /// <para>
    /// <b>Settings that did not take are not written again at every Outlook start.</b> An app that cannot
    /// hold or show one of them would differ for ever, so a register that left one as it was is remembered
    /// (<see cref="IMcpClientStatusStore.ReadNotTaken"/>), and an Outlook start makes the same one again only
    /// once RegisterAI, the app or what is asked has changed. An install, an update and a check in OutlookAI
    /// Settings try each time.
    /// </para>
    /// <para>
    /// <b>One at a time across processes.</b> Setup's helper, the add-in and Settings can start one at the
    /// same moment, and two writes to one app's configuration would race: each takes the named claim
    /// <see cref="ClaimName"/> first, on the thread that runs it, and gives it back when done.
    /// </para>
    /// <para>Never throws. Touches no Outlook object (Q164 (a)).</para>
    /// </summary>
    public static class McpClientReconciler
    {
        /// <summary>The claim every reconcile of the user's takes.</summary>
        public const string ClaimName = @"Local\OutlookAI.McpClientReconcile";

        /// <summary>
        /// How long a reconcile waits for another to finish: a status read and two writes at their longest,
        /// and a margin. One that is still not done by then is let be, and this one changes nothing.
        /// </summary>
        public static readonly TimeSpan ClaimWait = TimeSpan.FromSeconds(150);

        /// <summary>
        /// The step for one app (pure, T1-pinned): from whether the settings want OutlookAI there, the state
        /// RegisterAI read, whether it found the app's executable, and the entry's settings as it read them.
        /// </summary>
        /// <param name="client">RegisterAI's id for the app.</param>
        /// <param name="wanted">Whether the settings keep OutlookAI registered there.</param>
        /// <param name="state">RegisterAI's state word for the entry.</param>
        /// <param name="clientFound">Whether RegisterAI found the app's executable, which every write runs.</param>
        /// <param name="settings">The settings.</param>
        /// <param name="entry">The entry as RegisterAI read it, or null.</param>
        /// <param name="optionsTaken">Whether this RegisterAI takes the options beside the entry.</param>
        public static McpClientStep Plan(string client, bool wanted, string state, bool clientFound, McpClientSettings settings, RegisterAiEntry? entry, bool optionsTaken)
        {
            if (!clientFound)
                return McpClientStep.Nothing;

            switch (state)
            {
                case "absent":
                    return wanted ? McpClientStep.Register : McpClientStep.Nothing;
                case "ours-stale":
                    return wanted ? McpClientStep.Register : McpClientStep.Unregister;
                case "ours":
                    if (!wanted)
                        return McpClientStep.Unregister;
                    if (optionsTaken && RegisterAiOptions.Differs(settings, entry))
                        return McpClientStep.UpdateSettings;
                    return McpClientStep.Nothing;
                default:
                    // foreign, unreadable, unknown: not OutlookAI's to write.
                    return McpClientStep.Nothing;
            }
        }

        /// <summary>The product's reconcile: the install folder setup recorded, the RegisterAI in it, this machine's runtime, the stored settings, records and reading.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass)
        {
            string? installDir = McpClientRegistrar.InstalledDirectory();
            return Run(pass, installDir, installDir == null ? null : RegisterAiTool.Under(installDir),
                ServerDotnetRuntime.IsAvailable, McpClientSettingsStore.Read());
        }

        /// <summary>The product's reconcile for a given install folder and settings - setup's helper, which knows its own folder, and the uninstaller.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass, string? installDir, IRegisterAi? tool, Func<bool>? runtimeAvailable, McpClientSettings settings)
        {
            return Reconcile(pass, installDir, tool, runtimeAvailable, settings, () => DateTime.UtcNow,
                McpClientRecord.Write, new RegistryMcpClientStatusStore(), ClaimAcrossProcesses);
        }

        /// <summary>The reconcile itself, with everything it touches handed in, so T1 runs it against a fake RegisterAI. Never throws.</summary>
        public static McpClientReconcileResult Reconcile(
            McpClientPass pass,
            string? installDir,
            IRegisterAi? tool,
            Func<bool>? runtimeAvailable,
            McpClientSettings settings,
            Func<DateTime> utcNow,
            Action<string, McpClientPassReport>? record,
            IMcpClientStatusStore? store,
            Func<TimeSpan, IDisposable?> claim)
        {
            settings = settings ?? McpClientSettingsStore.From(null, null, null, null);
            var reports = new Dictionary<string, McpClientPassReport>(StringComparer.Ordinal);
            McpClientStatusReading reading;
            int writes = 0;

            IDisposable? held = null;
            try
            {
                held = claim(ClaimWait);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client reconcile claim: " + ex.Message);
            }

            try
            {
                if (held == null)
                {
                    reading = new McpClientStatusReading(tool?.Executable ?? "", false, "another OutlookAI process was changing the registration", Array.Empty<McpClientReading>());
                    foreach (string client in McpClients.All)
                    {
                        reports[client] = new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                            "Another OutlookAI process was changing the registration in " + McpClients.DisplayName(client) + " and had not finished within "
                            + ((int)ClaimWait.TotalSeconds) + " s, so this pass changed nothing. The next Outlook start tries again.",
                            null, null, utcNow());
                    }

                    return Finish(reports, reading, writes, record);
                }

                if (string.IsNullOrEmpty(installDir) || tool == null)
                {
                    reading = new McpClientStatusReading(tool?.Executable ?? "", false, "no installed OutlookAI was found", Array.Empty<McpClientReading>());
                    foreach (string client in McpClients.All)
                    {
                        reports[client] = new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                            "No installed OutlookAI was found (setup records its folder as InstallDir under HKCU\\" + AddInServerContract.AppKeyPath
                            + "), so nothing was registered in or removed from " + McpClients.DisplayName(client) + ".",
                            null, null, utcNow());
                    }

                    return Finish(reports, reading, writes, record);
                }

                string server = McpClientRegistrar.ServerPathUnder(installDir!);
                reading = McpClientRegistrar.ReadStatus(installDir!, tool, out RegisterAiDocument? document);
                if (!reading.Answered || document == null)
                {
                    bool missing = !tool.Exists;
                    foreach (string client in McpClients.All)
                    {
                        string app = McpClients.DisplayName(client);
                        reports[client] = missing
                            ? new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                                "RegisterAI is not installed at '" + tool.Executable + "', so OutlookAI did not check its entry in " + app + ". Running the OutlookAI installer again puts it there.",
                                null, null, utcNow())
                            : new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                                "OutlookAI could not read its entry in " + app + ": " + (reading.Problem ?? "RegisterAI gave no answer").TrimEnd('.') + ". Nothing was changed.",
                                null, null, utcNow());
                    }

                    SaveReading(store, reading, utcNow());
                    return Finish(reports, reading, writes, record);
                }

                bool optionsTaken = RegisterAiOptions.TakenBy(document);
                foreach (string client in McpClients.All)
                {
                    RegisterAiResult? result = document.For(client);
                    string state = result?.Before.State ?? "unknown";
                    bool found = !string.IsNullOrEmpty(result?.ClientPath);
                    bool wanted = settings.Wants(client);
                    McpClientStep step = Plan(client, wanted, state, found, settings, result?.Before, optionsTaken);
                    List<string>? options = optionsTaken ? RegisterAiOptions.Arguments(client, settings, result?.Before) : null;
                    string? attempt = options == null ? null : Attempt(document.Version, result?.ClientPath, options);
                    string? notTaken = attempt == null ? null : ReadNotTaken(store, client);
                    string note = SettingsNotRead(result);
                    if (step == McpClientStep.UpdateSettings && pass == McpClientPass.Launch && attempt != null && attempt == notTaken)
                    {
                        step = McpClientStep.Nothing;
                        note = " A setting OutlookAI asked for on it did not take last time, and neither RegisterAI nor " + McpClients.DisplayName(client)
                            + " has changed since, so OutlookAI did not ask again. Check again in OutlookAI Settings asks once more.";
                    }

                    if (step == McpClientStep.Nothing)
                    {
                        reports[client] = Unwritten(client, pass, wanted, state, found, result, server, note, utcNow());
                        continue;
                    }

                    if (step != McpClientStep.Unregister)
                    {
                        McpClientPassReport? blocked = CannotRegister(client, pass, server, runtimeAvailable, utcNow());
                        if (blocked != null)
                        {
                            reports[client] = blocked;
                            continue;
                        }
                    }

                    writes++;
                    RegisterAiResult? answer;
                    reports[client] = Write(client, pass, step, installDir!, server, tool, options, utcNow, out answer);
                    if (attempt != null && answer != null && step != McpClientStep.Unregister)
                    {
                        string? now = RegisterAiOptions.DidNotTake(settings, answer) ? attempt : null;
                        if (now != notTaken)
                            WriteNotTaken(store, client, now);
                    }
                }

                if (writes == 0)
                    SaveReading(store, reading, utcNow());
                else
                    ForgetReading(store);

                return Finish(reports, reading, writes, record);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                reading = new McpClientStatusReading(tool?.Executable ?? "", false, "the reconcile failed: " + ex.Message, Array.Empty<McpClientReading>());
                foreach (string client in McpClients.All)
                {
                    if (!reports.ContainsKey(client))
                    {
                        reports[client] = new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                            "Checking OutlookAI's entry in " + McpClients.DisplayName(client) + " failed: " + ex.Message.TrimEnd('.') + ".",
                            null, null, utcNow());
                    }
                }

                ForgetReading(store);
                return Finish(reports, reading, writes, record);
            }
            finally
            {
                held?.Dispose();
            }
        }

        /// <summary>What an app came to where no write was planned.</summary>
        private static McpClientPassReport Unwritten(string client, McpClientPass pass, bool wanted, string state, bool found, RegisterAiResult? result, string server, string note, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            switch (state)
            {
                case "ours":
                    if (wanted)
                    {
                        return new McpClientPassReport(pass, McpClientOutcome.AlreadyRegistered, null,
                            app + " has OutlookAI's mail server registered at '" + (result?.Before.Command ?? server) + "', as OutlookAI Settings say; nothing was written."
                            + note,
                            result?.Before.Command ?? server, result?.ClientPath, utc);
                    }

                    return CannotRemove(client, pass, result, utc);

                case "ours-stale":
                    if (wanted)
                    {
                        return new McpClientPassReport(pass, McpClientOutcome.ClientNotFound, null,
                            app + "'s entry for OutlookAI names '" + (result?.Before.Command ?? "<none>") + "', which is gone or is not this install's mail server, and "
                            + app + "'s command line, which would point it here, was not found for this user. To fix it by hand, run '"
                            + McpClientRegistrar.ManualRemoveCommand(client) + "', then '" + McpClientRegistrar.ManualAddCommand(client, server) + "'.",
                            result?.Before.Command, null, utc);
                    }

                    return CannotRemove(client, pass, result, utc);

                case "absent":
                    return wanted && !found
                        ? McpClientRegistrar.ClientNotFound(client, pass, false, server, utc)
                        : McpClientRegistrar.NothingToUnregister(client, pass, utc);

                case "foreign":
                    return wanted
                        ? new McpClientPassReport(pass, McpClientOutcome.Refused, null,
                            app + " has an 'outlookai' entry that OutlookAI did not write, naming '" + (result?.Before.Command ?? "<no local command>") + "'. "
                            + "Nothing was changed: OutlookAI never adopts, overwrites or removes an entry it did not write. To use this install instead, run '"
                            + McpClientRegistrar.ManualRemoveCommand(client) + "'; OutlookAI registers itself at the next Outlook start.",
                            result?.Before.Command, result?.ClientPath, utc)
                        : new McpClientPassReport(pass, McpClientOutcome.NothingToUnregister, null,
                            app + " has no entry of OutlookAI's. Its 'outlookai' entry, naming '" + (result?.Before.Command ?? "<no local command>")
                            + "', is not OutlookAI's and was left as it is.",
                            result?.Before.Command, result?.ClientPath, utc);

                case "unreadable":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, null,
                        (result?.Error ?? app + "'s configuration could not be read.").Trim() + " What " + app + " has registered is unknown, and OutlookAI changes nothing it could not read.",
                        null, result?.ClientPath, utc);

                default:
                    if (!found)
                        return McpClientRegistrar.ClientNotFound(client, pass, !wanted, server, utc);
                    return new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                        "OutlookAI could not read its entry in " + app + (string.IsNullOrWhiteSpace(result?.Error) ? "" : ": " + result!.Error!.Trim().TrimEnd('.'))
                        + ". Nothing was changed.",
                        null, result?.ClientPath, utc);
            }
        }

        /// <summary>That Codex's settings on an entry of ours could not be read and were left alone, as a sentence, or nothing.</summary>
        private static string SettingsNotRead(RegisterAiResult? result)
        {
            string? why = result?.Before.Codex?.Error;
            return why == null ? "" : " Its approval line and time limits could not be read, so OutlookAI left them as they are: " + why.Trim().TrimEnd('.') + ".";
        }

        /// <summary>
        /// A register, named by what its outcome hangs on: the RegisterAI, the app's executable it runs, and what
        /// it is asked. An update of the app may keep the path, so the file's time is in it.
        /// </summary>
        private static string Attempt(string? registerAiVersion, string? clientPath, IEnumerable<string> options)
        {
            string written = "";
            try
            {
                if (clientPath != null)
                    written = File.GetLastWriteTimeUtc(clientPath).ToString("o", CultureInfo.InvariantCulture);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException || ex is NotSupportedException)
            {
                // Its path and its options still tell it from another.
            }

            return string.Join(" | ", registerAiVersion, clientPath, written, string.Join(" ", options));
        }

        private static string? ReadNotTaken(IMcpClientStatusStore? store, string client)
        {
            if (store == null)
                return null;
            try
            {
                return store.ReadNotTaken(client);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings not taken, read: " + ex.Message);
                return null;
            }
        }

        private static void WriteNotTaken(IMcpClientStatusStore? store, string client, string? attempt)
        {
            if (store == null)
                return;
            try
            {
                store.WriteNotTaken(client, attempt);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings not taken, write: " + ex.Message);
            }
        }

        /// <summary>An entry of ours the settings keep out, where the app's command line, which removes it, was not found.</summary>
        private static McpClientPassReport CannotRemove(string client, McpClientPass pass, RegisterAiResult? result, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            return new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                "OutlookAI Settings keep OutlookAI out of " + app + ", but " + app + "'s command line, which removes the entry, was not found for this user, so the entry naming '"
                + (result?.Before.Command ?? "<none>") + "' is still there. To remove it by hand, run: " + McpClientRegistrar.ManualRemoveCommand(client),
                result?.Before.Command, null, utc);
        }

        /// <summary>Why a register may not run - no server, or no runtime for it - or null when it may.</summary>
        private static McpClientPassReport? CannotRegister(string client, McpClientPass pass, string server, Func<bool>? runtimeAvailable, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            if (!File.Exists(server))
            {
                return new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                    "The mail server is not installed at '" + server + "', so there is nothing to register in " + app + ".", server, null, utc);
            }

            if (runtimeAvailable != null && !runtimeAvailable())
            {
                return new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                    "The .NET 11 runtime the mail server needs is not installed, so OutlookAI did not register it in " + app + ", where it could not start. "
                    + "Running the OutlookAI installer again sets the runtime up, and then registers it.",
                    server, null, utc);
            }

            return null;
        }

        /// <summary>The one write a step needs, what it came to, and RegisterAI's own <paramref name="answer"/>, null when it gave none.</summary>
        private static McpClientPassReport Write(string client, McpClientPass pass, McpClientStep step, string installDir, string server, IRegisterAi tool, IReadOnlyList<string>? options, Func<DateTime> utcNow, out RegisterAiResult? answer)
        {
            answer = null;
            bool removing = step == McpClientStep.Unregister;
            try
            {
                List<string> arguments = removing
                    ? McpClientRegistrar.UnregisterArguments(client, installDir)
                    : McpClientRegistrar.RegisterArguments(client, installDir, options);

                RegisterAiRun run = tool.Run(arguments, McpClientRegistrar.PassWait);
                if (!RegisterAiDocument.TryRead(run, out RegisterAiDocument? document, out string problem))
                    return McpClientRegistrar.NoAnswer(client, pass, removing, tool, problem, server, utcNow());

                RegisterAiResult? result = answer = document!.For(client);
                if (result == null)
                    return McpClientRegistrar.NoAnswer(client, pass, removing, tool, "its answer carried nothing about " + McpClients.DisplayName(client), server, utcNow());

                return removing
                    ? McpClientRegistrar.RemovalReport(client, pass, result, server, utcNow())
                    : McpClientRegistrar.RegistrationReport(client, pass, result, server, utcNow());
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                string app = McpClients.DisplayName(client);
                return new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    (removing ? "Removing OutlookAI's mail server from " + app + " failed: " : "Registering OutlookAI's mail server in " + app + " failed: ")
                    + ex.Message.TrimEnd('.') + ". "
                    + (removing
                        ? app + " may still point at it. To remove it by hand, run: " + McpClientRegistrar.ManualRemoveCommand(client)
                        : "To add it by hand, run: " + McpClientRegistrar.ManualAddCommand(client, server)),
                    server, null, utcNow());
            }
        }

        private static McpClientReconcileResult Finish(Dictionary<string, McpClientPassReport> reports, McpClientStatusReading reading, int writes, Action<string, McpClientPassReport>? record)
        {
            if (record != null)
            {
                foreach (KeyValuePair<string, McpClientPassReport> pair in reports)
                {
                    try
                    {
                        record(pair.Key, pair.Value);
                    }
                    catch (Exception ex) when (!(ex is OutOfMemoryException))
                    {
                        System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
                    }
                }
            }

            return new McpClientReconcileResult(reports, reading, writes);
        }

        private static void SaveReading(IMcpClientStatusStore? store, McpClientStatusReading reading, DateTime utc)
        {
            if (store == null)
                return;
            try
            {
                store.Write(reading, utc);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status save: " + ex.Message);
            }
        }

        private static void ForgetReading(IMcpClientStatusStore? store)
        {
            if (store == null)
                return;
            try
            {
                store.Forget();
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client status forget: " + ex.Message);
            }
        }

        /// <summary>The claim across processes: a named mutex, held by the thread that runs the reconcile, or null when another holds it past the wait.</summary>
        public static IDisposable? ClaimAcrossProcesses(TimeSpan wait)
        {
            var mutex = new Mutex(false, ClaimName);
            bool owned;
            try
            {
                owned = mutex.WaitOne(wait);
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
