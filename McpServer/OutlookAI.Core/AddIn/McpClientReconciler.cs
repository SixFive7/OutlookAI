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
    /// needs.
    /// </para>
    /// <para>
    /// <b>An app a person switched off is left out of that call and then taken out</b> (the maintainer's choice of
    /// 2026-12-27, his 16 (b) to RegisterAI: <c>register</c> never removes, and the program that registers takes its own
    /// entry out). <c>--except-harness</c> only skips the app and says what it holds, so an <c>unregister</c> for
    /// that app alone follows while there is something of ours to take out (<see cref="KeepOut"/>).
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
        /// How long a pass waits for another to finish: the five runs of RegisterAI the longest one makes with the three
        /// apps of today - <c>describe</c>, <c>register</c>, and one more per app, which takes our entry out of it or the old
        /// time limits off it - each at <see cref="McpClientRegistrar.RunWait"/>, and a margin. One that is still not
        /// done by then is let be, and this one changes nothing.
        /// </summary>
        public static readonly TimeSpan ClaimWait = TimeSpan.FromSeconds(180);

        /// <summary>
        /// THE ONE PLACE THE SWITCHES PER APP BECOME ARGUMENTS of a <c>register</c>: nothing while every app is on, so that
        /// RegisterAI does every app it knows, and one option to leave an app out for each that is off.
        /// </summary>
        /// <param name="switchedOff">The apps that are off and that this RegisterAI knows: one it does not know is a usage error, which registers nothing.</param>
        public static IReadOnlyList<string> HarnessArguments(IEnumerable<string> switchedOff)
        {
            return switchedOff.SelectMany(h => new[] { RegisterAiOptions.ExceptHarnessOption, h }).ToList();
        }

        /// <summary>The product's pass: the install folder setup recorded, the RegisterAI in it and the stored settings.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass)
        {
            return Run(pass, McpClientRegistrar.InstalledDirectory());
        }

        /// <summary>The product's pass for a given install folder - setup's helper, which knows its own.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass, string? installDir)
        {
            // Before the claim: a download can take minutes, and a switch used in OutlookAI Settings meanwhile must not wait for it.
            string? lastTry = SetUpMissingRuntime(pass, installDir, ServerDotnetRuntime.IsAvailable, helper => RuntimeSetupTool.Run(helper, RuntimeSetupTool.Wait));
            return Reconcile(pass, installDir, installDir == null ? null : RegisterAiTool.Under(installDir), ServerDotnetRuntime.IsAvailable,
                McpClientSettingsStore.ReadToActOn, (client, owed) => McpClientSettingsStore.WriteRemovalOwed(client, owed), () => DateTime.UtcNow,
                McpClientRecord.Write, new RegistryMcpClientStatusStore(), wait => ProcessClaim.Take(ClaimName, wait), lastTry);
        }

        /// <summary>
        /// Puts the mail server's runtime in place at an Outlook start where it is missing, by the helper setup runs
        /// (<see cref="RuntimeSetupTool"/>): setup could not, or was cut off, and nothing else tries before the next
        /// release. Not in setup's own passes, which follow setup's own run of the helper, nor in OutlookAI Settings,
        /// where a person waits for an answer.
        /// </summary>
        /// <param name="setUp">Runs the helper at this path and says what became of it, or null when the runtime is there.</param>
        /// <returns>What became of the try, for the pass to say, or null.</returns>
        public static string? SetUpMissingRuntime(McpClientPass pass, string? installDir, Func<bool> runtimeAvailable, Func<string, string?> setUp)
        {
            if (pass != McpClientPass.Launch || installDir == null || runtimeAvailable())
                return null;
            return setUp(RuntimeSetupTool.PathUnder(installDir));
        }

        /// <summary>
        /// The pass itself, with everything it touches handed in, so T1 runs it against a fake RegisterAI. The settings
        /// are read once the claim is held, so that a pass that waited does not undo a switch used meanwhile. Never throws.
        /// </summary>
        /// <param name="lastTry">What became of the try to set the runtime up just before (<see cref="SetUpMissingRuntime"/>), or null.</param>
        public static McpClientReconcileResult Reconcile(
            McpClientPass pass,
            string? installDir,
            IRegisterAi? tool,
            Func<bool> runtimeAvailable,
            Func<McpClientSettings> settings,
            Action<string, bool> removalOwed,
            Func<DateTime> utcNow,
            Action<McpClientReconcileResult> record,
            IMcpClientStatusStore store,
            Func<TimeSpan, IDisposable?> claim,
            string? lastTry = null)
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

                    Work(run, installDir, tool, () => runtimeAvailable() ? null : ServerDotnetRuntime.MissingText(lastTry), settings, removalOwed);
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
        private static void Work(PassRun run, string? installDir, IRegisterAi? tool, Func<string?> runtimeMissing, Func<McpClientSettings> settings, Action<string, bool> removalOwed)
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
                    McpClientSettings chosen;
                    try
                    {
                        chosen = settings();
                    }
                    catch (Exception ex) when (!(ex is OutOfMemoryException))
                    {
                        // Never as if every app were on: like a RegisterAI that does not say which apps it knows (Bring).
                        run.Trouble(McpClientOutcome.Failed, "OutlookAI could not read which AI apps you switched off, so it changed nothing in any: "
                            + ex.Message.TrimEnd('.') + ". The next Outlook start tries again.");
                        return;
                    }

                    Bring(run, installDir!, tool, runtimeMissing, chosen, removalOwed);
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                run.Reading = null;
                run.Trouble(McpClientOutcome.Failed, "Checking OutlookAI's registration in the AI apps failed: " + ex.Message.TrimEnd('.') + ".");
            }
        }

        /// <summary>Brings every app to the settings.</summary>
        private static void Bring(PassRun run, string installDir, IRegisterAi tool, Func<string?> runtimeMissing, McpClientSettings settings, Action<string, bool> removalOwed)
        {
            // A switch can be older than the RegisterAI beside it, and newer: only an app this one knows may be named.
            var off = new List<string>();
            if (settings.SwitchedOff.Count > 0)
            {
                if (!RegisterAiDocument.TryReadHarnesses(tool.Run(McpClientRegistrar.DescribeArguments(), McpClientRegistrar.RunWait), out IReadOnlyList<string>? known, out RegisterAiProblem? problem))
                {
                    run.NoAnswer(tool, problem!);
                    return;
                }

                off.AddRange(settings.SwitchedOff.Where(id => known!.Contains(id, StringComparer.Ordinal)));
            }

            bool registering = CanRegister(run, installDir, runtimeMissing);
            RegisterAiDocument? answer = null;
            if (registering)
                answer = run.Ask(tool, McpClientRegistrar.RegisterArguments(installDir, HarnessArguments(off).Concat(RegisterAiOptions.Approval(settings))));
            else if (off.Count > 0)
                answer = run.Ask(tool, McpClientRegistrar.StatusArguments(installDir));

            // Either answer is about every app, the ones left out included.
            if (answer != null)
                run.Reading = new McpClientStatusReading(tool.Executable, answer, null);

            foreach (RegisterAiResult result in answer?.Results ?? Array.Empty<RegisterAiResult>())
            {
                if (off.Contains(result.Harness))
                    KeepOut(run, installDir, tool, result.Harness, result, settings, removalOwed);
                else if (registering)
                    run.Reports.Add(TakeLimitsOff(run, installDir, tool, settings, result, McpClientRegistrar.RegistrationReport(run.Pass, result, run.UtcNow())));
            }

            foreach (string client in off.Where(id => answer?.For(id) == null))
                KeepOut(run, installDir, tool, client, null, settings, removalOwed);

            // RegisterAI's exit code 5: it found none of the apps it knows.
            if (registering && answer != null && answer.ExitCode == 5)
            {
                run.Trouble(McpClientOutcome.ClientNotFound, "RegisterAI found none of these apps on this PC: " + string.Join(", ", answer.Results.Select(r => r.Name))
                    + ". OutlookAI registers itself at the first Outlook start after one is installed.");
            }
        }

        /// <summary>Whether there is a mail server to register and a runtime for it; why not is said in the pass.</summary>
        private static bool CanRegister(PassRun run, string installDir, Func<string?> runtimeMissing)
        {
            string server = McpClientRegistrar.ServerPathUnder(installDir);
            if (!File.Exists(server))
            {
                run.Trouble(McpClientOutcome.NotAttempted, "The mail server is not installed at '" + server + "', so there is nothing to register.");
                return false;
            }

            string? missing = runtimeMissing();
            if (missing != null)
            {
                run.Trouble(McpClientOutcome.NotAttempted, missing);
                return false;
            }

            return true;
        }

        /// <summary>
        /// Takes our entry out of one app that is off, where there can be something of ours: an entry that is ours or
        /// that could not be read, or a removal still owed (<see cref="McpClientSettings.RemovalOwed"/>). Owed it stays
        /// while RegisterAI says the removal failed (exit code 1) or left the approval behind (6), or gives no answer.
        /// </summary>
        /// <param name="found">What the app holds, or null where nothing says.</param>
        private static void KeepOut(PassRun run, string installDir, IRegisterAi tool, string client, RegisterAiResult? found, McpClientSettings settings, Action<string, bool> removalOwed)
        {
            bool wasOwed = settings.RemovalOwed.Contains(client, StringComparer.Ordinal);
            if (!wasOwed && (found == null || (!found.After.IsOurs && found.After.State != "unreadable")))
            {
                if (found != null)
                    run.Reports.Add(McpClientRegistrar.KeptOutReport(run.Pass, found, run.UtcNow()));
                return;
            }

            RegisterAiDocument? answered = run.Ask(tool, McpClientRegistrar.UnregisterArguments(installDir, Named(client)));
            run.Reading = null;
            bool owed = answered == null || answered.ExitCode == 1 || answered.ExitCode == 6;
            if (owed != wasOwed)
                removalOwed(client, owed);
            if (answered?.For(client) is RegisterAiResult result)
                run.Reports.Add(McpClientRegistrar.RemovalReport(run.Pass, result, run.UtcNow()));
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

            // With the approval again: a register that says nothing of it approves where the entry has no line.
            RegisterAiDocument? answered = run.Ask(tool, McpClientRegistrar.RegisterArguments(installDir, Named(result.Harness).Concat(RegisterAiOptions.Approval(settings)).Concat(limits)));
            run.Reading = null;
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

        /// <summary>One app alone, for the two calls that are about one: a removal, and the old time limits.</summary>
        private static IReadOnlyList<string> Named(string harness)
        {
            return new[] { RegisterAiOptions.HarnessOption, harness };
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
            public void Trouble(McpClientOutcome outcome, string detail, string? log = null)
            {
                Problem = new McpClientPassReport("", "", Pass, Problem == null ? outcome : McpClientOutcome.Failed, null,
                    Problem == null ? detail : Problem.Detail + " " + detail, null, UtcNow(),
                    Problem == null ? log : Problem.Log + " " + (log ?? detail));
            }

            /// <summary>One run of RegisterAI: its answer, or null with why in <see cref="Problem"/>.</summary>
            public RegisterAiDocument? Ask(IRegisterAi tool, IReadOnlyList<string> arguments)
            {
                if (RegisterAiDocument.TryRead(tool.Run(arguments, McpClientRegistrar.RunWait), out RegisterAiDocument? document, out RegisterAiProblem? problem))
                    return document;

                NoAnswer(tool, problem!);
                return null;
            }

            /// <summary>Says that a run of RegisterAI gave no answer, in the pass and in the reading: then nothing is known of any app.</summary>
            public void NoAnswer(IRegisterAi tool, RegisterAiProblem problem)
            {
                RegisterAiProblem said = McpClientRegistrar.NoAnswer(tool, problem);
                Reading = new McpClientStatusReading(tool.Executable, null, said);
                string next = Pass == McpClientPass.Uninstall ? ". An AI app may still point at OutlookAI's mail server." : ". The next Outlook start tries again.";
                Trouble(McpClientOutcome.Failed, said.Text + next, said.Log + next);
            }
        }

    }
}
