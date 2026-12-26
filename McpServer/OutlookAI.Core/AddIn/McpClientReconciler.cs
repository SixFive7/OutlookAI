using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one pass came to.</summary>
    public sealed class McpClientReconcileResult
    {
        public McpClientReconcileResult(IReadOnlyList<McpClientPassReport> reports, McpClientPassReport? problem, McpClientStatusReading? reading)
        {
            Reports = reports;
            Problem = problem;
            Reading = reading;
        }

        /// <summary>One report per app RegisterAI answered about.</summary>
        public IReadOnlyList<McpClientPassReport> Reports { get; }

        /// <summary>What concerns the pass as a whole - nothing could be run, no answer, no app found - or null.</summary>
        public McpClientPassReport? Problem { get; }

        /// <summary>What every app holds after the pass, where an answer of the pass itself says so; else null.</summary>
        public McpClientStatusReading? Reading { get; }
    }

    /// <summary>
    /// KEEPING EVERY APP AS OUTLOOKAI SETTINGS SAY (the maintainer's answer of 2026-12-15 to Q250 and Q252,
    /// in his words: <i>"I want registration (if enabled in the browserai settings and by default it is)
    /// to make sure the registration is re-done if need be on every install, update and launch so that it
    /// follows the settings as set in browserai. Communicate to outlookai that I want it to function there
    /// the same way."</i>). The one pass setup's helper runs at install, update and uninstall, the add-in at
    /// every Outlook start and OutlookAI Settings when a setting changes.
    /// <para>
    /// <b>One call that names no app</b> (decided by the maintainer 2026-12-26: <i>"I want both browserai and
    /// outlookai to register the default registerai way (all harnesses no specific timeouts) by default. Only if
    /// the user goes into the gui of either browserai or outlookai and there specify a specific harness to be
    /// enabled/disabled do I want these apps to use the advanced registerai options to set that."</i>).
    /// RegisterAI reads every app it knows and writes only where one differs, so <c>register</c> is all a pass
    /// needs. With an app switched off it takes two: a <c>status</c>, which names the other apps
    /// (<see cref="HarnessArguments"/>) and says whether the one that is off still has an entry of ours to
    /// take out, and a <c>register</c> for the others.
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
        /// <summary>The claim every pass of the user's takes.</summary>
        public const string ClaimName = @"Local\OutlookAI.McpClientReconcile";

        /// <summary>
        /// How long a pass waits for another to finish: the four runs of RegisterAI the longest one makes, each at
        /// <see cref="McpClientRegistrar.RunWait"/>, and a margin. One that is still not done by then is let be, and
        /// this one changes nothing.
        /// </summary>
        public static readonly TimeSpan ClaimWait = TimeSpan.FromSeconds(150);

        /// <summary>
        /// THE ONE PLACE THE SWITCHES PER APP BECOME ARGUMENTS: nothing while every app is on, so that RegisterAI does
        /// every app it knows, and each other app by its id once a person has switched one off. Null when that
        /// leaves no app, because naming none would mean all of them. RegisterAI plans an option that names the app
        /// to leave out; it then takes the place of this method's body, and of the <c>status</c> run that
        /// finds the others.
        /// </summary>
        /// <param name="settings">The switches.</param>
        /// <param name="status">What RegisterAI reported, whose apps are named; not needed while every app is on.</param>
        public static IReadOnlyList<string>? HarnessArguments(McpClientSettings settings, RegisterAiDocument? status)
        {
            if (settings.SwitchedOff.Count == 0)
                return Array.Empty<string>();
            List<string> others = status == null ? new List<string>() : status.Results.Select(r => r.Harness).Where(settings.Wants).ToList();
            return others.Count == 0 ? null : Named(others);
        }

        /// <summary>The product's pass: the install folder setup recorded, the RegisterAI in it and the stored settings.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass)
        {
            return Run(pass, McpClientRegistrar.InstalledDirectory());
        }

        /// <summary>The product's pass for a given install folder - setup's helper, which knows its own.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass, string? installDir)
        {
            return Reconcile(pass, installDir, installDir == null ? null : RegisterAiTool.Under(installDir), ServerDotnetRuntime.IsAvailable,
                McpClientSettingsStore.Read(), () => DateTime.UtcNow, McpClientRecord.Write, new RegistryMcpClientStatusStore(), ClaimAcrossProcesses);
        }

        /// <summary>The pass itself, with everything it touches handed in, so T1 runs it against a fake RegisterAI. Never throws.</summary>
        public static McpClientReconcileResult Reconcile(
            McpClientPass pass,
            string? installDir,
            IRegisterAi? tool,
            Func<bool> runtimeAvailable,
            McpClientSettings settings,
            Func<DateTime> utcNow,
            Action<McpClientReconcileResult> record,
            IMcpClientStatusStore store,
            Func<TimeSpan, IDisposable?> claim)
        {
            var run = new PassRun(pass, utcNow);
            try
            {
                using (IDisposable? held = claim(ClaimWait))
                {
                    if (held == null)
                    {
                        run.Trouble(McpClientOutcome.NotAttempted, "Another OutlookAI process was changing the registration in the AI apps and had not finished within "
                            + (int)ClaimWait.TotalSeconds + " s, so this pass changed nothing. The next Outlook start tries again.");
                        return Finish(run, record);
                    }

                    Work(run, installDir, tool, runtimeAvailable, settings);
                    if (run.Reading == null)
                        store.Forget();
                    else
                        store.Write(run.Reading, utcNow());
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                run.Trouble(McpClientOutcome.Failed, "Checking OutlookAI's registration in the AI apps failed: " + ex.Message.TrimEnd('.') + ".");
            }

            return Finish(run, record);
        }

        /// <summary>The pass, once the claim is held. Never throws.</summary>
        private static void Work(PassRun run, string? installDir, IRegisterAi? tool, Func<bool> runtimeAvailable, McpClientSettings settings)
        {
            try
            {
                if (string.IsNullOrEmpty(installDir) || tool == null)
                {
                    run.Trouble(McpClientOutcome.NotAttempted, "No installed OutlookAI was found (setup records its folder as InstallDir under HKCU\\"
                        + AddInServerContract.AppKeyPath + "), so nothing was registered or removed.");
                }
                else if (!tool.Exists)
                {
                    run.Trouble(McpClientOutcome.NotAttempted, "RegisterAI is not installed at '" + tool.Executable
                        + "', so nothing was registered or removed. Running the OutlookAI installer again puts it there.");
                }
                else if (run.Pass == McpClientPass.Uninstall)
                {
                    RegisterAiDocument? removed = run.Ask(tool, McpClientRegistrar.UnregisterArguments(installDir!, Enumerable.Empty<string>()));
                    foreach (RegisterAiResult result in removed?.Results ?? Array.Empty<RegisterAiResult>())
                        run.Reports.Add(McpClientRegistrar.RemovalReport(run.Pass, result, run.UtcNow()));
                }
                else
                {
                    Bring(run, installDir!, tool, runtimeAvailable, settings);
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                run.Reading = null;
                run.Trouble(McpClientOutcome.Failed, "Checking OutlookAI's registration in the AI apps failed: " + ex.Message.TrimEnd('.') + ".");
            }
        }

        /// <summary>Brings every app to the settings.</summary>
        private static void Bring(PassRun run, string installDir, IRegisterAi tool, Func<bool> runtimeAvailable, McpClientSettings settings)
        {
            RegisterAiDocument? status = null;
            if (settings.SwitchedOff.Count > 0)
            {
                status = run.Ask(tool, McpClientRegistrar.StatusArguments(installDir));
                if (status == null)
                    return;
                run.Reading = new McpClientStatusReading(tool.Executable, status, null);
                KeepOut(run, installDir, tool, status, settings);
            }

            IReadOnlyList<string>? harnesses = HarnessArguments(settings, status);
            if (harnesses == null)
                return;

            string server = McpClientRegistrar.ServerPathUnder(installDir);
            if (!File.Exists(server))
            {
                run.Trouble(McpClientOutcome.NotAttempted, "The mail server is not installed at '" + server + "', so there is nothing to register.");
                return;
            }

            if (!runtimeAvailable())
            {
                run.Trouble(McpClientOutcome.NotAttempted, "The .NET 11 runtime the mail server needs is not installed, so OutlookAI did not register it where it could not start. "
                    + "Running the OutlookAI installer again sets the runtime up, and then registers it.");
                return;
            }

            RegisterAiDocument? registered = run.Ask(tool, McpClientRegistrar.RegisterArguments(installDir, harnesses.Concat(RegisterAiOptions.Approval(settings))));
            if (registered == null)
                return;

            // The answer to a call about every app says what each holds now. One about some of them does not, and
            // the status before it still does only while nothing was written.
            if (status == null)
                run.Reading = new McpClientStatusReading(tool.Executable, registered, null);
            else if (registered.Results.Any(Wrote))
                run.Reading = null;

            foreach (RegisterAiResult result in registered.Results)
                run.Reports.Add(TakeLimitsOff(run, installDir, tool, settings, result, McpClientRegistrar.RegistrationReport(run.Pass, result, run.UtcNow())));

            // RegisterAI's exit code 5 of a call about every app. A call that names apps gives it when any one of them is
            // missing, so the results are asked and not the code.
            if (registered.Results.All(r => r.Action == "harness-not-found"))
            {
                run.Trouble(McpClientOutcome.ClientNotFound, "RegisterAI found none of these apps on this PC: " + string.Join(", ", registered.Results.Select(r => r.Name))
                    + ". OutlookAI registers itself at the first Outlook start after one is installed.");
            }
        }

        /// <summary>Takes our entry out of every app that is switched off and still has one.</summary>
        private static void KeepOut(PassRun run, string installDir, IRegisterAi tool, RegisterAiDocument status, McpClientSettings settings)
        {
            List<RegisterAiResult> off = status.Results.Where(r => !settings.Wants(r.Harness)).ToList();
            List<string> ours = off.Where(r => r.After.IsOurs).Select(r => r.Harness).ToList();
            RegisterAiDocument? removed = null;
            if (ours.Count > 0)
            {
                removed = run.Ask(tool, McpClientRegistrar.UnregisterArguments(installDir, Named(ours)));
                run.Reading = null;
            }

            foreach (RegisterAiResult result in off)
            {
                if (!result.After.IsOurs)
                    run.Reports.Add(McpClientRegistrar.KeptOutReport(run.Pass, result, run.UtcNow()));
                else if (removed?.For(result.Harness) is RegisterAiResult answer)
                    run.Reports.Add(McpClientRegistrar.RemovalReport(run.Pass, answer, run.UtcNow()));
            }
        }

        /// <summary>
        /// Takes OutlookAI's old time limits off Codex's entry while it still has one
        /// (<see cref="RegisterAiOptions.LimitsToTakeOff"/>), in a call for that app alone, so that a limit a person
        /// set in another app stays.
        /// </summary>
        private static McpClientPassReport TakeLimitsOff(PassRun run, string installDir, IRegisterAi tool, McpClientSettings settings, RegisterAiResult result, McpClientPassReport report)
        {
            IReadOnlyList<string> limits = RegisterAiOptions.LimitsToTakeOff(result.Harness, result.After);
            if (limits.Count == 0)
                return report;

            run.Reading = null;
            // With the approval again: a register that says nothing of it approves where the entry has no line.
            RegisterAiDocument? answered = run.Ask(tool, McpClientRegistrar.RegisterArguments(installDir, Named(new[] { result.Harness }).Concat(RegisterAiOptions.Approval(settings)).Concat(limits)));
            RegisterAiResult? now = answered?.For(result.Harness);
            if (now == null)
                return report;

            McpClientPassReport after = McpClientRegistrar.RegistrationReport(run.Pass, now, run.UtcNow());
            return after.Outcome != McpClientOutcome.SettingsUpdated
                ? after
                : new McpClientPassReport(report.Client, report.Name, report.Pass,
                    report.Outcome == McpClientOutcome.Registered ? report.Outcome : after.Outcome, report.Outcome == McpClientOutcome.Registered ? report.Action : after.Action,
                    report.Detail + " The time limits an earlier OutlookAI wrote there are off, so " + report.Name + "'s own apply.", after.Command, after.Utc);
        }

        private static IReadOnlyList<string> Named(IEnumerable<string> harnesses)
        {
            return harnesses.SelectMany(h => new[] { RegisterAiOptions.HarnessOption, h }).ToList();
        }

        /// <summary>Whether RegisterAI wrote, or tried to: anything but its words for having left the entry as it was.</summary>
        private static bool Wrote(RegisterAiResult result)
        {
            return result.Action != "none" && result.Action != "harness-not-found" && result.Action != "refused-foreign" && result.Action != "refused-unreadable";
        }

        private static McpClientReconcileResult Finish(PassRun run, Action<McpClientReconcileResult> record)
        {
            var result = new McpClientReconcileResult(run.Reports, run.Problem, run.Reading);
            try
            {
                record(result);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
            }

            return result;
        }

        /// <summary>What a pass has come to so far.</summary>
        private sealed class PassRun
        {
            public PassRun(McpClientPass pass, Func<DateTime> utcNow)
            {
                Pass = pass;
                UtcNow = utcNow;
            }

            public McpClientPass Pass { get; }

            public Func<DateTime> UtcNow { get; }

            public List<McpClientPassReport> Reports { get; } = new List<McpClientPassReport>();

            public McpClientPassReport? Problem { get; private set; }

            public McpClientStatusReading? Reading { get; set; }

            /// <summary>Says something of the pass as a whole, after what was said before.</summary>
            public void Trouble(McpClientOutcome outcome, string detail)
            {
                Problem = new McpClientPassReport("", "", Pass, Problem == null ? outcome : McpClientOutcome.Failed, null,
                    Problem == null ? detail : Problem.Detail + " " + detail, null, UtcNow());
            }

            /// <summary>One run of RegisterAI: its answer, or null with why in <see cref="Problem"/>.</summary>
            public RegisterAiDocument? Ask(IRegisterAi tool, IReadOnlyList<string> arguments)
            {
                if (RegisterAiDocument.TryRead(tool.Run(arguments, McpClientRegistrar.RunWait), out RegisterAiDocument? document, out string problem))
                    return document;

                string noAnswer = McpClientRegistrar.NoAnswer(tool, problem);
                Reading = new McpClientStatusReading(tool.Executable, null, noAnswer);
                Trouble(McpClientOutcome.Failed, noAnswer
                    + (Pass == McpClientPass.Uninstall ? ". An AI app may still point at OutlookAI's mail server." : ". The next Outlook start tries again."));
                return null;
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
