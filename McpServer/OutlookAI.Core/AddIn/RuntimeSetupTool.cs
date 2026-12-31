// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// THE ONE PLACE OUTLOOKAI RUNS THE HELPER THAT SETS UP THE MAIL SERVER'S .NET RUNTIME outside setup:
    /// <c>{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe</c>, with no argument, no window and no shell. Only a file of that
    /// name, given by its full path, is ever started (<see cref="MayStart"/>). It downloads Microsoft's package, checks it and
    /// puts it in place itself, one process at a time, so a second one waits for the first and finds the runtime there.
    /// <para>
    /// The add-in runs it at an Outlook start while the runtime is missing (<see cref="McpClientReconciler.SetUpMissingRuntime"/>):
    /// a silent update replaces the server first and sets the runtime up after, so an update without a network took a
    /// server that worked away, and nothing tried again until the next release (the release review, 2026-12-28).
    /// </para>
    /// </summary>
    public static class RuntimeSetupTool
    {
        /// <summary>The folder under the install folder the installer puts it in.</summary>
        public const string FolderName = "RuntimeSetup";

        /// <summary>The executable's file name.</summary>
        public const string FileName = "OutlookAI.RuntimeSetup.exe";

        /// <summary>The longest wait for it: more than its own limits come to, so one that is let be is stuck.</summary>
        public static readonly TimeSpan Wait = TimeSpan.FromHours(1);

        /// <summary>The path in an install.</summary>
        public static string PathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", FolderName, FileName);
        }

        /// <summary>Whether <paramref name="path"/> is one this class may start at all: a full path to a file of <see cref="FileName"/>.</summary>
        public static bool MayStart(string path)
        {
            return RegisterAiTool.IsProgram(path, FileName);
        }

        /// <summary>Runs it and waits for it. Never throws; never on Outlook's own thread.</summary>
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
                        return "The last try did not start.";
                    if (!process.WaitForExit((int)wait.TotalMilliseconds))
                        return "The last try was not done within " + wait.TotalMinutes.ToString("0", CultureInfo.InvariantCulture) + " minutes.";
                    return Sentence(process.ExitCode);
                }
            }
            catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return "The last try did not start: " + ex.Message.TrimEnd('.') + ".";
            }
        }

        /// <summary>
        /// What the helper's exit code says to a person, or null for 0. The codes are <c>PrivateRuntime.ExitCode</c>'s,
        /// which setup reads too.
        /// </summary>
        public static string? Sentence(int exitCode)
        {
            switch (exitCode)
            {
                case 0: return null;
                case 10: return "The last try could not download it.";
                case 11: return "The last try was given another file than the one Microsoft publishes, and did not use it.";
                case 12: return "The last try could not unpack it.";
                case 13: return "The last try could not put it in place.";
                case 15: return "The last try found no room for it on the disk.";
                default: return "The last try failed (code " + exitCode.ToString(CultureInfo.InvariantCulture) + ").";
            }
        }
    }
}
