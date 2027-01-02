// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Runs the helper that puts the mail server's .NET runtime in place, <c>{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe</c>,
    /// without an argument, a window or a shell, and only by its full path and under that name (<see cref="MayStart"/>). It downloads
    /// Microsoft's package, checks it and unpacks it, one run at a time: a second one waits for the first and finds the runtime there.
    /// <para>
    /// The add-in runs it at an Outlook start while the runtime is missing (<see cref="McpClientReconciler.SetUpMissingRuntime"/>).
    /// A silent update replaces the server first and fetches the runtime after, so an update without a network leaves a server that
    /// cannot start, and nothing else would try before the next release.
    /// </para>
    /// </summary>
    public static class RuntimeSetupTool
    {
        /// <summary>The folder it is in, under the install folder.</summary>
        public const string FolderName = "RuntimeSetup";

        /// <summary>The executable's file name.</summary>
        public const string FileName = "OutlookAI.RuntimeSetup.exe";

        /// <summary>The longest wait for it: more than its own limits come to, so one that takes longer is stuck, and is left alone.</summary>
        public static readonly TimeSpan Wait = TimeSpan.FromHours(1);

        /// <summary>The path in an install.</summary>
        public static string PathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", FolderName, FileName);
        }

        /// <summary>Whether this class may start <paramref name="path"/>: a full path to a file named <see cref="FileName"/>.</summary>
        public static bool MayStart(string path)
        {
            return RegisterAiTool.IsProgram(path, FileName);
        }

        /// <summary>Runs it and waits for it. Never throws. Not for Outlook's own thread.</summary>
        /// <returns>Null when it says the runtime is in place, else one sentence on what became of the try.</returns>
        public static string? Run(string executable, TimeSpan wait)
        {
            if (!MayStart(executable) || !File.Exists(executable))
                return "The program that fetches it is missing from OutlookAI's own folder.";

            var start = new ProcessStartInfo(executable)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetDirectoryName(executable) ?? "",
            };
            try
            {
                using (Process? process = Process.Start(start))
                {
                    if (process == null)
                        return "The program that fetches it did not start.";
                    if (!process.WaitForExit((int)wait.TotalMilliseconds))
                        return "The last try was not done within " + wait.TotalMinutes.ToString("0", CultureInfo.InvariantCulture) + " minutes.";
                    return Sentence(process.ExitCode);
                }
            }
            catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return "The program that fetches it did not start: " + ex.Message.TrimEnd('.') + ".";
            }
        }

        /// <summary>
        /// What the helper's exit code says to a person; null for 0. The codes are <c>PrivateRuntime.ExitCode</c>'s. The helper prints
        /// this sentence as its last line, which setup shows in its message.
        /// </summary>
        public static string? Sentence(int exitCode)
        {
            switch (exitCode)
            {
                case 0: return null;
                case 10: return "The runtime could not be downloaded.";
                case 11: return "The download was not the file Microsoft publishes, so it was not used.";
                case 12: return "The runtime could not be unpacked.";
                case 13: return "The runtime could not be put in place.";
                case 14: return "Setting up the runtime failed, and the log says why.";
                case 15: return "There is no room for the runtime on the disk.";
                default: return "Setting it up failed (code " + exitCode.ToString(CultureInfo.InvariantCulture) + ").";
            }
        }
    }
}
