// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

        /// <summary>
        /// What every app holds once the pass is done, or why that is not known. Null after an uninstall, and after a pass
        /// that did not get its turn or found no install.
        /// </summary>
        public McpClientStatusReading? Reading { get; }
    }

    /// <summary>What OutlookAI keeps about the AI apps between passes, beside the last reading: the person's switches, the removals still owed and what each pass came to.</summary>
    public interface IMcpClientStore : IMcpClientStatusStore
    {
        /// <summary>The settings to act on; throws where they cannot be read.</summary>
        McpClientSettings ReadToActOn();

        /// <summary>Whether the next pass still owes <paramref name="client"/>, which is off, a removal.</summary>
        void WriteRemovalOwed(string client, bool owed);

        /// <summary>Keeps what a pass came to, for a person.</summary>
        void Record(McpClientReconcileResult result);

        /// <summary>Deletes the copy of Claude Code's configuration that v3.1.0.325 kept, where it is still there (<see cref="OldClaudeConfigCopy"/>).</summary>
        void DropOldClaudeCopy();
    }

    /// <summary>The product's: in the registry, under <see cref="AddInServerContract.McpClientsKeyPath"/>; the old copy alone is a file.</summary>
    public sealed class RegistryMcpClientStore : RegistryMcpClientStatusStore, IMcpClientStore
    {
        /// <inheritdoc/>
        public McpClientSettings ReadToActOn()
        {
            return McpClientSettingsStore.ReadToActOn();
        }

        /// <inheritdoc/>
        public void WriteRemovalOwed(string client, bool owed)
        {
            McpClientSettingsStore.WriteRemovalOwed(client, owed);
        }

        /// <inheritdoc/>
        public void Record(McpClientReconcileResult result)
        {
            McpClientRecord.Write(result);
        }

        /// <inheritdoc/>
        public void DropOldClaudeCopy()
        {
            OldClaudeConfigCopy.DeleteFrom(OldClaudeConfigCopy.UserFolder);
        }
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
    /// entry out). <c>--except-harness</c> only skips the app and says what it holds, so one <c>unregister</c> for
    /// every such app that may still hold something of ours follows (<see cref="KeepOut"/>).
    /// </para>
    /// <para>
    /// <b>One run at a time for the whole user.</b> Setup's helper, the add-in, Settings and every mail server can run
    /// RegisterAI at the same moment. A pass, and a reading of what the apps hold
    /// (<see cref="McpClientStatusCache"/>), each take the claim <see cref="ClaimName"/> first, on the thread that runs
    /// them, and write down what they came to before they give it back. So the settings, the record and the reading that
    /// stand are always those of the last one.
    /// </para>
    /// <para>Never throws. Touches no Outlook object (Q164 (a)).</para>
    /// </summary>
    public static class McpClientReconciler
    {
        /// <summary>
        /// The claim every run of RegisterAI takes: one per Windows user, whatever session they are in, as
        /// the apps' own files are.
        /// </summary>
        public static string ClaimName
        {
            get { return @"Global\OutlookAI.RegisterAi." + WindowsUser.Sid(); }
        }

        /// <summary>
        /// The runs of RegisterAI the longest pass makes, whatever number of apps there is: <c>describe</c>,
        /// <c>register</c>, the <c>unregister</c> for the apps that are off, the call that takes OutlookAI's old time
        /// limits off, and <c>status</c>.
        /// </summary>
        public const int MostRuns = 5;

        /// <summary>
        /// How long a pass waits for another to finish: as long as one can take. One that is still not done by then is
        /// let be, and this one changes nothing.
        /// </summary>
        public static readonly TimeSpan ClaimWait = TimeSpan.FromTicks((McpClientRegistrar.RunWait + RegisterAiTool.OutputDrain).Ticks * MostRuns);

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
            return Run(pass, McpClientRegistrar.InstalledDirectory);
        }

        /// <summary>The product's pass for a given install folder - setup's helper, which knows its own.</summary>
        public static McpClientReconcileResult Run(McpClientPass pass, string installDir)
        {
            return Run(pass, () => installDir);
        }

        private static McpClientReconcileResult Run(McpClientPass pass, Func<string?> installDir)
        {
            // Before the claim: a download can take minutes, and a switch used in OutlookAI Settings meanwhile must not wait for it.
            string? lastTry = SetUpMissingRuntime(pass, installDir(), ServerDotnetRuntime.IsInstalled, helper => RuntimeSetupTool.Run(helper, RuntimeSetupTool.Wait));
            return Reconcile(pass, installDir, RegisterAiTool.Under, () => ServerDotnetRuntime.IsAvailable() ? null : ServerDotnetRuntime.MissingText(lastTry),
                new RegistryMcpClientStore(), wait => ProcessClaim.Take(ClaimName, wait), () => DateTime.UtcNow);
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
        /// The pass itself, with everything it touches handed in, so T1 runs it against a fake RegisterAI. The install
        /// folder and the settings are read once the claim is held, so that a pass that waited neither registers what
        /// was uninstalled meanwhile nor undoes a switch used meanwhile. Never throws.
        /// </summary>
        /// <param name="installDir">The install folder, or null where there is none.</param>
        /// <param name="registerAi">The RegisterAI of an install folder.</param>
        /// <param name="runtimeMissing">What to say while the mail server's runtime is not there, else null.</param>
        /// <param name="claim">The claim, or null when another process still holds it after the wait.</param>
        public static McpClientReconcileResult Reconcile(
            McpClientPass pass,
            Func<string?> installDir,
            Func<string, IRegisterAi> registerAi,
            Func<string?> runtimeMissing,
            IMcpClientStore store,
            Func<TimeSpan, IDisposable?> claim,
            Func<DateTime> utcNow)
        {
            var run = new PassRun(pass, utcNow);
            IDisposable? held = null;
            try
            {
                try
                {
                    held = claim(ClaimWait);
                    if (held == null)
                    {
                        // Its record is written without the claim. The process that has it writes its own after this one.
                        run.Trouble(McpClientOutcome.NotAttempted, "Another OutlookAI process was changing the registration in the AI apps and had not finished within "
                            + (int)ClaimWait.TotalSeconds + " s, so this pass changed nothing." + run.Next);
                    }
                    else
                    {
                        Work(run, installDir(), registerAi, runtimeMissing, store);
                    }
                }
                catch (Exception ex) when (!(ex is OutOfMemoryException))
                {
                    run.Reading = null;
                    run.Trouble(McpClientOutcome.Failed, "Checking OutlookAI's registration in the AI apps failed: " + ex.Message.TrimEnd('.') + ".");
                }

                var result = new McpClientReconcileResult(run.Reports, run.Problem, run.Reading);
                Keep(store, result, held != null, utcNow);
                return result;
            }
            finally
            {
                held?.Dispose();
            }
        }

        /// <summary>Writes down what a pass came to, and what every app holds after one that had the claim. Never throws.</summary>
        private static void Keep(IMcpClientStore store, McpClientReconcileResult result, bool held, Func<DateTime> utcNow)
        {
            try
            {
                store.Record(result);
                if (held && result.Reading == null)
                    store.Forget();
                else if (held)
                    store.Write(result.Reading!, utcNow());
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
            }
        }

        /// <summary>The pass, once the claim is held.</summary>
        private static void Work(PassRun run, string? installDir, Func<string, IRegisterAi> registerAi, Func<string?> runtimeMissing, IMcpClientStore store)
        {
            if (string.IsNullOrEmpty(installDir))
            {
                run.Trouble(McpClientOutcome.NotAttempted, "No installed OutlookAI was found (setup records its folder as InstallDir under HKCU\\"
                    + AddInServerContract.AppKeyPath + "), so nothing was registered or removed.");
                return;
            }

            IRegisterAi tool = registerAi(installDir!);
            if (!tool.Exists)
            {
                run.Trouble(McpClientOutcome.NotAttempted, "RegisterAI is not installed at '" + tool.Executable
                    + "', so nothing was registered or removed." + InstallAgain);
            }
            else if (run.Pass == McpClientPass.Uninstall)
            {
                RegisterAiDocument? removed = run.Ask(tool, McpClientRegistrar.UnregisterArguments(installDir!, Enumerable.Empty<string>()));
                foreach (RegisterAiResult result in removed?.Results ?? Array.Empty<RegisterAiResult>())
                    run.Reports.Add(McpClientRegistrar.RemovalReport(run.Pass, result, run.UtcNow()));
            }
            else
            {
                Bring(run, installDir!, tool, runtimeMissing, store);
            }

            // Where the pass's last answer came before a change, or there was none, RegisterAI is asked once more.
            if (run.Pass == McpClientPass.Uninstall)
                run.Reading = null;
            else if (run.Reading == null)
                run.Reading = McpClientRegistrar.ReadStatus(installDir!, tool);
        }

        /// <summary>What a person does about a file of OutlookAI's own that is not there.</summary>
        private const string InstallAgain = " Running the OutlookAI installer again puts it there.";

        /// <summary>Brings every app to the settings.</summary>
        private static void Bring(PassRun run, string installDir, IRegisterAi tool, Func<string?> runtimeMissing, IMcpClientStore store)
        {
            McpClientSettings settings;
            try
            {
                settings = store.ReadToActOn();
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Never as if every app were on: like a RegisterAI that does not say which apps it knows, below.
                run.Trouble(McpClientOutcome.Failed, "OutlookAI could not read which AI apps you switched off, so it changed nothing in any: "
                    + ex.Message.TrimEnd('.') + "." + run.Next);
                return;
            }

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
                run.Reading = new McpClientStatusReading(answer, null);

            KeepOut(run, installDir, tool, off, answer, settings, store);
            if (!registering || answer == null)
                return;

            foreach (RegisterAiResult result in answer.Results.Where(r => !off.Contains(r.Harness)))
            {
                McpClientPassReport report = TakeLimitsOff(run, installDir, tool, settings, result, McpClientRegistrar.RegistrationReport(run.Pass, result, run.UtcNow()));
                run.Reports.Add(report);
                if (report.Client == McpClients.ClaudeCode && report.HasTheEntry)
                    store.DropOldClaudeCopy();
            }

            // RegisterAI's exit code 5: it found none of the apps it knows.
            if (answer.ExitCode == 5)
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
                run.Trouble(McpClientOutcome.NotAttempted, "The mail server is not installed at '" + server + "', so there is nothing to register." + InstallAgain);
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
        /// Takes our entry out of every app that is off and may hold something of ours, in one call: an entry that is ours
        /// or that this OutlookAI cannot judge, or a removal still owed (<see cref="McpClientSettings.RemovalOwed"/>).
        /// It stays owed until the app is as asked.
        /// </summary>
        /// <param name="answer">What every app holds, or null where nothing says.</param>
        private static void KeepOut(PassRun run, string installDir, IRegisterAi tool, IReadOnlyList<string> off, RegisterAiDocument? answer, McpClientSettings settings, IMcpClientStore store)
        {
            var takeOut = new List<string>();
            foreach (string client in off)
            {
                RegisterAiResult? found = answer?.For(client);
                if (settings.RemovalOwed.Contains(client, StringComparer.Ordinal) || (found != null && found.After.MayBeOurs))
                    takeOut.Add(client);
                else if (found != null)
                    run.Reports.Add(McpClientRegistrar.KeptOutReport(run.Pass, found, run.UtcNow()));
            }

            if (takeOut.Count == 0)
                return;

            RegisterAiDocument? removed = run.Ask(tool, McpClientRegistrar.UnregisterArguments(installDir, Named(takeOut)));
            run.Reading = null;
            foreach (string client in takeOut)
            {
                RegisterAiResult? result = removed?.For(client);
                McpClientPassReport? report = result == null ? null : McpClientRegistrar.RemovalReport(run.Pass, result, run.UtcNow());
                if (report != null)
                    run.Reports.Add(report);
                bool owed = report == null || !report.IsWhatWasAskedFor;
                if (owed != settings.RemovalOwed.Contains(client, StringComparer.Ordinal))
                    store.WriteRemovalOwed(client, owed);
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

            // With the approval again: a register that says nothing of it approves where the entry has no line.
            RegisterAiDocument? answered = run.Ask(tool, McpClientRegistrar.RegisterArguments(installDir, Named(new[] { result.Harness }).Concat(RegisterAiOptions.Approval(settings)).Concat(limits)));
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

        /// <summary>These apps alone, for the two calls that are not about every one: a removal, and the old time limits.</summary>
        private static IEnumerable<string> Named(IEnumerable<string> harnesses)
        {
            return harnesses.SelectMany(h => new[] { RegisterAiOptions.HarnessOption, h });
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

            /// <summary>What comes after a pass that did not do its work: another one, or after an uninstall none.</summary>
            public string Next
            {
                get { return Pass == McpClientPass.Uninstall ? " An AI app may still point at OutlookAI's mail server." : " The next Outlook start tries again."; }
            }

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
                Reading = new McpClientStatusReading(null, said);
                Trouble(McpClientOutcome.Failed, said.Text + "." + Next, said.Log + "." + Next);
            }
        }
    }
}
