// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using OutlookAI.Core.AddIn;

namespace OutlookAI.RuntimeSetup
{
    /// <summary>
    /// Setup's helper, which setup runs hidden after it has copied its files, at every install and every silent update. It puts the mail
    /// server's .NET runtime in place and exits with <see cref="PrivateRuntime.ExitCode"/>: 0 when the server has a runtime to start on,
    /// and the log says why where not. With <c>--from &lt;folder&gt;</c> it first looks there for Microsoft's package
    /// (<see cref="PrivateRuntime.PackageFileName"/>); setup gives the folder it was started from. It prints how far the download is and,
    /// as its last line, why the server has no runtime (<see cref="RuntimeSetupTool.Sentence"/>), for setup to show.
    /// <para>
    /// With <c>--reconcile-clients install|update</c>, or <c>--unregister-clients</c> from the uninstaller, it does
    /// <see cref="McpClientsStep"/>: the mail server's entries in the AI apps.
    /// </para>
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            if (McpClientsStep.Wants(args))
                return McpClientsStep.Run(args);

            string? from = null;
            if (args.Length == 2 && args[0] == "--from" && args[1].Length > 0)
                from = args[1];
            else if (args.Length != 0)
                return (int)PrivateRuntime.ExitCode.BadArguments;

            int exitCode = (int)PrivateRuntime.Run(from, Print);
            if (RuntimeSetupTool.Sentence(exitCode) is string sentence)
                Print(sentence);
            return exitCode;
        }

        private static void Print(string line)
        {
            try
            {
                Console.Out.WriteLine(line);
            }
            catch (IOException)
            {
                // Nobody reads any more, and the runtime is still wanted.
            }
        }
    }
}
