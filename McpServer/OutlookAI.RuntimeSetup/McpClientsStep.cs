// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// SETUP'S PASS FOR THE AI APPS (Q246, decided by the maintainer 2026-12-15: "do it the same as
    /// browserai"; and his answer of the same day to Q250 and Q252: "I want registration (if enabled in the
    /// browserai settings and by default it is) to make sure the registration is re-done if need be on
    /// every install, update and launch so that it follows the settings as set in browserai").
    /// Setup runs this helper with <c>--reconcile-clients install</c> or <c>--reconcile-clients update</c>
    /// after it has set up the server's runtime - every install and every silent update - and its
    /// uninstaller runs it with <c>--unregister-clients</c> before it removes the files. The pass is
    /// OutlookAI.Core's <see cref="McpClientReconciler"/>, the one the add-in runs at every Outlook start
    /// and OutlookAI Settings when a setting changes; this reads the arguments, writes a line for every app
    /// RegisterAI answered about, which setup puts in its log, and turns what they came to into one exit
    /// code. The pass records each app's report.
    /// <para>
    /// <b>An update is the same step.</b> The updater runs setup itself, silently, and nothing limits how
    /// long setup waits for this helper - unlike the Velopack hook BrowserAI moved its update pass out of -
    /// so install and update both reconcile here. The install folder is the one this helper sits in:
    /// <c>{app}\RuntimeSetup\</c>.
    /// </para>
    /// </summary>
    public static class McpClientsStep
    {
        public const string ReconcileVerb = "--reconcile-clients";
        public const string UnregisterVerb = "--unregister-clients";

        /// <summary>What setup reads from the exit code: the worst any app came to. The record says why.</summary>
        public enum ExitCode
        {
            /// <summary>Every app is as the settings say, or is not installed for this user.</summary>
            Done = 0,
            BadArguments = 2,

            /// <summary>An entry OutlookAI did not write, or a configuration that could not be read: nothing changed there.</summary>
            Refused = 20,

            /// <summary>RegisterAI ran and a change was not made, or it gave no answer.</summary>
            Failed = 21,

            /// <summary>Nothing was run for an app: RegisterAI, the server or its runtime is not installed.</summary>
            NotAttempted = 22,

            /// <summary>Every entry is as asked, and the approval or a time limit on one is not: RegisterAI's exit code 6.</summary>
            SettingsNotSet = 23,
        }

        /// <summary>Whether the arguments ask for this step at all.</summary>
        public static bool Wants(string[] args)
        {
            return args.Length > 0 && (args[0] == ReconcileVerb || args[0] == UnregisterVerb);
        }

        /// <summary>
        /// The product's run: this helper's install folder, and the lines in UTF-8, which setup reads them as. Beside the
        /// registration the server is started once (<see cref="ServerWarmUp"/>); an uninstall is about to delete it.
        /// </summary>
        public static int Run(string[] args)
        {
            string here = Path.GetDirectoryName(typeof(McpClientsStep).Assembly.Location) ?? "";
            string installDir = Path.GetDirectoryName(here) ?? "";
            using (ServerWarmUp? warmUp = args[0] == ReconcileVerb ? ServerWarmUp.Start(Path.Combine(installDir, McpClientRegistrar.InstalledServerRelativePath)) : null)
            using (var output = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)))
            {
                ExitCode code = Run(args, pass => McpClientReconciler.Run(pass, installDir), output);
                if (warmUp != null)
                    Write(output, warmUp.Outcome(ServerWarmUp.WaitAfterTheRest));
                return (int)code;
            }
        }

        private static void Write(TextWriter output, string line)
        {
            try
            {
                output.WriteLine(line);
            }
            catch (IOException)
            {
                // Nobody may be reading; the record holds what became of each app.
            }
        }

        /// <summary>The step itself, with the reconcile handed in, so T1 runs it against a fake RegisterAI.</summary>
        public static ExitCode Run(string[] args, Func<McpClientPass, McpClientReconcileResult> reconcile, TextWriter output)
        {
            McpClientPass pass;
            if (args.Length == 2 && args[0] == ReconcileVerb && args[1] == "install")
                pass = McpClientPass.Install;
            else if (args.Length == 2 && args[0] == ReconcileVerb && args[1] == "update")
                pass = McpClientPass.Update;
            else if (args.Length == 1 && args[0] == UnregisterVerb)
                pass = McpClientPass.Uninstall;
            else
                return ExitCode.BadArguments;

            McpClientReconcileResult result = reconcile(pass);
            ExitCode worst = ExitCode.Done;
            foreach (McpClientPassReport report in result.Reports.Concat(new[] { result.Problem }).OfType<McpClientPassReport>())
            {
                Write(output, (report.Name.Length > 0 ? report.Name + ": " : "") + McpClientPassReport.Word(report.Outcome) + ": " + report.Log);
                worst = Worse(worst, ToExitCode(report.Outcome));
            }

            return worst;
        }

        /// <summary>The exit code for an outcome.</summary>
        public static ExitCode ToExitCode(McpClientOutcome outcome)
        {
            switch (outcome)
            {
                case McpClientOutcome.Refused: return ExitCode.Refused;
                case McpClientOutcome.Failed: return ExitCode.Failed;
                case McpClientOutcome.NotAttempted: return ExitCode.NotAttempted;
                case McpClientOutcome.SettingsNotSet: return ExitCode.SettingsNotSet;
                default: return ExitCode.Done;
            }
        }

        /// <summary>The worse of two exit codes: failed, then refused, then not attempted, then a setting that did not take, then done.</summary>
        public static ExitCode Worse(ExitCode a, ExitCode b)
        {
            return Rank(a) >= Rank(b) ? a : b;
        }

        private static int Rank(ExitCode code)
        {
            switch (code)
            {
                case ExitCode.Failed: return 4;
                case ExitCode.Refused: return 3;
                case ExitCode.NotAttempted: return 2;
                case ExitCode.SettingsNotSet: return 1;
                default: return 0;
            }
        }
    }
}
