// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// OutlookAI's mail server in the AI apps on this PC, from the add-in's side: every app kept as OutlookAI Settings say
    /// (<see cref="McpClientReconciler"/>), and the <c>.mcp.json</c> of one project, which a button in the settings window writes
    /// (<see cref="McpConfigEditor"/>). It uses no Outlook object, so it may run on a worker thread.
    /// </summary>
    internal static class McpRegistrationService
    {
        /// <summary>
        /// Brings every app to what OutlookAI Settings say. Only an install that setup recorded is registered: nobody is asked first,
        /// so a developer build must never register its own server. Never throws; null when it could not run at all. Not on the UI
        /// thread: it runs RegisterAI, and at an Outlook start it first waits for the download of the mail server's .NET runtime where
        /// that is missing.
        /// </summary>
        internal static McpClientReconcileResult ReconcileClients(McpClientPass pass)
        {
            try
            {
                return McpClientReconciler.Run(pass);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP client reconcile: " + ex.Message);
                return null;
            }
            finally
            {
                if (pass == McpClientPass.Launch)
                    WriteStartupMarker(DateTime.UtcNow);
            }
        }

        /// <summary>
        /// When the pass of an Outlook start was done, failed or not. Nothing in the product reads it: the testbed's
        /// <c>Install-OutlookAIAddIn.ps1</c> looks for it as a sign that the add-in started.
        /// </summary>
        private static void WriteStartupMarker(DateTime utc)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(AddInServerContract.McpKeyPath))
                {
                    if (key != null)
                        key.SetValue(AddInServerContract.McpLastReconcileUtcValueName, utc.ToString("o", CultureInfo.InvariantCulture), RegistryValueKind.String);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP startup marker: " + ex.Message);
            }
        }

        /// <summary>
        /// Puts the mail server into the <c>.mcp.json</c> of <paramref name="folderPath"/>, for that project alone, beside the servers
        /// and settings that are there. A file that does not parse is refused. Claude Code asks the person to approve the server when it
        /// first uses it in that folder; that question is theirs to answer. Never throws.
        /// </summary>
        internal static bool TryRegisterInProject(string folderPath, out string configPath, out string error)
        {
            configPath = "";
            error = "";

            try
            {
                if (string.IsNullOrEmpty(folderPath) || !Directory.Exists(folderPath))
                {
                    error = "That folder no longer exists.";
                    return false;
                }

                string serverPath = ResolveInstalledServerPath();
                if (serverPath == null)
                {
                    error = "The OutlookAI mail server was not found next to the installed add-in, so there is nothing to register.";
                    return false;
                }

                string command = McpConfigEditor.PreferredCommand(serverPath, McpConfigEditor.ProcessEnvironmentLookup());
                configPath = Path.Combine(folderPath, McpConfigEditor.ProjectConfigFileName);

                // Only a file that is not there may be made from nothing: one that reads empty may be one that is just being written
                // (McpConfigEditor.ExistsButReadsEmpty).
                bool fileExists = File.Exists(configPath);
                string raw = "";
                if (fileExists)
                {
                    try
                    {
                        raw = ReadSharedSettled(configPath);
                    }
                    catch (Exception ex)
                    {
                        error = "Could not read the existing " + McpConfigEditor.ProjectConfigFileName + ": " + ex.Message;
                        return false;
                    }
                }

                string updated, buildError;
                if (!McpConfigEditor.TryBuildProjectConfig(raw, fileExists, command, out updated, out buildError))
                {
                    error = "The existing " + McpConfigEditor.ProjectConfigFileName
                            + " could not be updated safely — " + buildError + ". It was left untouched.";
                    return false;
                }

                // Already right: no write, so no change in source control.
                if (string.Equals(updated, raw, StringComparison.Ordinal))
                    return true;

                string writeError;
                if (!TryWriteAtomically(configPath, updated, out writeError))
                {
                    error = "Could not write " + configPath + ": " + writeError;
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        // ===== The installed server =====

        /// <summary>How far up from this assembly to look for the McpServer folder. An installed add-in lies beside it.</summary>
        private const int ServerSearchParentLevels = 4;

        /// <summary>The installed server's program, or null when there is none: under the folder setup recorded, else near this assembly.</summary>
        internal static string ResolveInstalledServerPath()
        {
            try
            {
                string installDir = McpClientRegistrar.InstalledDirectory();
                if (installDir != null)
                {
                    string candidate = McpClientRegistrar.ServerPathUnder(installDir);
                    if (File.Exists(candidate))
                        return Path.GetFullPath(candidate);
                }

                string dir = Path.GetDirectoryName(typeof(McpRegistrationService).Assembly.Location);
                for (int i = 0; i < ServerSearchParentLevels && !string.IsNullOrEmpty(dir); i++)
                {
                    string candidate = McpClientRegistrar.ServerPathUnder(dir);
                    if (File.Exists(candidate))
                        return Path.GetFullPath(candidate);
                    dir = Path.GetDirectoryName(dir);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP server path resolve: " + ex.Message);
            }

            return null;
        }

        // ===== Files =====

        private const int EmptyReadAttempts = 3;
        private const int EmptyReadPauseMs = 50;

        /// <summary>
        /// Reads the file, and again while it reads empty: Claude Code empties it before it writes it, and a read in between finds
        /// nothing. The caller refuses one that stays empty. About 100 ms at most, because the settings window waits for it.
        /// </summary>
        private static string ReadSharedSettled(string path)
        {
            string text = ReadShared(path);

            for (int attempt = 1; attempt < EmptyReadAttempts && text.Trim().Length == 0; attempt++)
            {
                System.Threading.Thread.Sleep(EmptyReadPauseMs);
                try
                {
                    text = ReadShared(path);
                }
                catch (Exception ex)
                {
                    // The empty read stands, and the caller refuses it.
                    System.Diagnostics.Debug.WriteLine("config re-read: " + ex.Message);
                    break;
                }
            }

            return text;
        }

        /// <summary>Reads a file that Claude Code may have open for writing, which <see cref="File.ReadAllText(string)"/> cannot.</summary>
        private static string ReadShared(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = new StreamReader(stream))
            {
                return reader.ReadToEnd();
            }
        }

        /// <summary>
        /// Writes a new file beside the old one and swaps the two, so that the file is never half written. The copy of the old one that
        /// the swap leaves is deleted.
        /// </summary>
        private static bool TryWriteAtomically(string targetPath, string content, out string error)
        {
            error = null;
            string dir = Path.GetDirectoryName(targetPath);
            string name = Path.GetFileName(targetPath);
            string temp = Path.Combine(dir, name + ".outlookai-new");
            string backup = Path.Combine(dir, name + ".outlookai-backup");

            try
            {
                // No BOM: Claude Code reads it as plain UTF-8.
                File.WriteAllText(temp, content, new UTF8Encoding(false));

                if (File.Exists(targetPath))
                    File.Replace(temp, targetPath, backup, true);
                else
                    File.Move(temp, targetPath);

                try { if (File.Exists(backup)) File.Delete(backup); }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine("backup cleanup: " + ex.Message); }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch { }
                return false;
            }
        }
    }
}
