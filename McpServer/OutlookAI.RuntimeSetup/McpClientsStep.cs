// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// Setup's pass over the AI apps. Setup runs this helper with <c>--reconcile-clients install</c> or
    /// <c>--reconcile-clients update</c> after it has put the mail server's runtime in place, and the uninstaller with
    /// <c>--unregister-clients</c> before it removes the files. The pass itself is <see cref="McpClientReconciler"/>, the same as at
    /// an Outlook start. This reads the arguments, writes a line for setup's log about every app, and makes one exit code of what
    /// they came to.
    /// </summary>
    public static class McpClientsStep
    {
        public const string ReconcileVerb = "--reconcile-clients";
        public const string UnregisterVerb = "--unregister-clients";

        /// <summary>The exit code for setup: the worst that any app came to. The record says why.</summary>
        public enum ExitCode
        {
            /// <summary>Every app is as the settings say, or is not installed for this user.</summary>
            Done = 0,
            BadArguments = 2,

            /// <summary>An entry OutlookAI did not write, or a configuration that could not be read: nothing changed there.</summary>
            Refused = 20,

            /// <summary>RegisterAI ran and a change was not made, or it gave no answer.</summary>
            Failed = 21,

            /// <summary>Nothing was run for an app: RegisterAI, the mail server or its runtime is not installed.</summary>
            NotAttempted = 22,

            /// <summary>Every entry is as asked, but the approval or a time limit of one is not: RegisterAI's exit code 6.</summary>
            SettingsNotSet = 23,
        }

        /// <summary>Whether the arguments ask for this step.</summary>
        public static bool Wants(string[] args)
        {
            return args.Length > 0 && (args[0] == ReconcileVerb || args[0] == UnregisterVerb);
        }

        /// <summary>
        /// The step for the install folder that this helper is in (<c>{app}\RuntimeSetup\</c>), with its lines in UTF-8, as setup reads
        /// them. Beside the registration the mail server is started once (<see cref="ServerWarmUp"/>), but not at an uninstall, which is
        /// about to delete it.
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
                // Nobody has to be reading; the record has what became of each app.
            }
        }

        /// <summary>The step itself, with the pass handed in.</summary>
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

        /// <summary>The worse of two exit codes: failed, then refused, not attempted, a setting that did not take, and done.</summary>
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
