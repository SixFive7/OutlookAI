using System;
using System.IO;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// SETUP'S PASS FOR THE CHATGPT APP (Q246, decided by the maintainer 2026-12-15: "do it the same as
    /// browserai"). Setup runs this helper with <c>--register-codex install</c> or
    /// <c>--register-codex update</c> after it has set up the server's runtime - every install and
    /// every silent update - and its uninstaller runs it with <c>--unregister-codex</c> before it
    /// removes the files. The pass is OutlookAI.Core's <see cref="McpClientRegistrar"/>, the one the
    /// Settings buttons run too; this reads the arguments, records the outcome
    /// (<see cref="McpClientRecord"/>) and turns it into an exit code setup logs.
    /// <para>
    /// <b>An update is the same step.</b> The updater runs setup itself, silently, and nothing limits
    /// how long setup waits for this helper - unlike the Velopack hook BrowserAI moved its update pass
    /// out of - so install and update both register here. The install folder is the one this helper
    /// sits in: <c>{app}\RuntimeSetup\</c>.
    /// </para>
    /// </summary>
    public static class CodexRegistrationStep
    {
        public const string RegisterVerb = "--register-codex";
        public const string UnregisterVerb = "--unregister-codex";

        /// <summary>What setup reads from the exit code. The record says why.</summary>
        public enum ExitCode
        {
            /// <summary>Registered, already registered, removed, nothing to remove, or no Codex for this user.</summary>
            Done = 0,
            BadArguments = 2,

            /// <summary>An entry OutlookAI did not write, or a configuration that could not be read: nothing changed.</summary>
            Refused = 20,

            /// <summary>RegisterAI or Codex ran and the change was not made, or RegisterAI gave no answer.</summary>
            Failed = 21,

            /// <summary>Nothing was run: RegisterAI, the server or its runtime is not installed.</summary>
            NotAttempted = 22,
        }

        /// <summary>Whether the arguments ask for this step at all.</summary>
        public static bool Wants(string[] args)
        {
            return args.Length > 0 && (args[0] == RegisterVerb || args[0] == UnregisterVerb);
        }

        /// <summary>The product's run: this helper's install folder, the RegisterAI in it, this machine's runtime and registry.</summary>
        public static int Run(string[] args)
        {
            string here = Path.GetDirectoryName(typeof(CodexRegistrationStep).Assembly.Location) ?? "";
            string installDir = Path.GetDirectoryName(here) ?? "";
            // The pass is recorded, and the last status reading forgotten: what Codex holds may have
            // changed, so the next outlook_health takes a new reading rather than showing the old one.
            return (int)Run(args, installDir, RegisterAiTool.Under(installDir), ServerDotnetRuntime.IsAvailable, DateTime.UtcNow,
                (client, report) =>
                {
                    McpClientRecord.Write(client, report);
                    RegistryMcpClientStatusStore.Invalidate();
                },
                Console.Out);
        }

        /// <summary>The step itself, with everything it touches handed in, so T1 runs it against a fake RegisterAI.</summary>
        public static ExitCode Run(
            string[] args,
            string installDir,
            IRegisterAi tool,
            Func<bool> runtimeAvailable,
            DateTime utc,
            Action<string, McpClientPassReport> record,
            TextWriter output)
        {
            McpClientPass pass;
            if (args.Length == 2 && args[0] == RegisterVerb && args[1] == "install")
                pass = McpClientPass.Install;
            else if (args.Length == 2 && args[0] == RegisterVerb && args[1] == "update")
                pass = McpClientPass.Update;
            else if (args.Length == 1 && args[0] == UnregisterVerb)
                pass = McpClientPass.Uninstall;
            else
                return ExitCode.BadArguments;

            McpClientPassReport report = McpClientRegistrar.ApplyToCodex(pass, installDir, tool, runtimeAvailable, utc);
            record(McpClients.Codex, report);
            try
            {
                output.WriteLine(McpClientPassReport.Word(report.Outcome) + ": " + report.Detail);
            }
            catch (IOException)
            {
                // Hidden, a console may have nowhere to write; the record holds the same.
            }

            return ToExitCode(report.Outcome);
        }

        /// <summary>The exit code for an outcome.</summary>
        public static ExitCode ToExitCode(McpClientOutcome outcome)
        {
            switch (outcome)
            {
                case McpClientOutcome.Refused: return ExitCode.Refused;
                case McpClientOutcome.Failed: return ExitCode.Failed;
                case McpClientOutcome.NotAttempted: return ExitCode.NotAttempted;
                default: return ExitCode.Done;
            }
        }
    }
}
