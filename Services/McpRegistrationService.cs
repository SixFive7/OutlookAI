using System;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// OutlookAI's mail server in the AI apps on this PC, from the add-in's side.
    ///
    ///  - EVERY APP, FOR THE USER: kept as OutlookAI Settings say, at every Outlook start - the
    ///    maintainer's answer of 2026-12-15 to Q250 and Q252, in his words: "I want registration (if
    ///    enabled in the browserai settings and by default it is) to make sure the registration is
    ///    re-done if need be on every install, update and launch so that it follows the settings as set
    ///    in browserai. Communicate to outlookai that I want it to function there the same way." The
    ///    work is OutlookAI.Core's <see cref="McpClientReconciler"/>, the reconcile setup's helper runs
    ///    at install and update: one RegisterAI run about every app it knows, which writes only where an
    ///    entry differs. Until that day the add-in wrote Claude Code's <c>~/.claude.json</c> itself and
    ///    asked the user first; both are gone.
    ///    It touches no COM and no Outlook object model, so it runs on a worker thread.
    ///
    ///  - PROJECT SCOPE (<c>&lt;project&gt;/.mcp.json</c>) is a one-shot, explicit action from the
    ///    settings dialog. That file is normally committed to source control, and Claude Code asks the
    ///    user to approve the server the first time it opens the project - that prompt is the user's,
    ///    not ours to answer. The text surgery lives in <see cref="McpConfigEditor"/>, which is unit-tested
    ///    (T1): a file that does not parse is never written, nor one that exists but reads back empty;
    ///    only our entry is rendered, every other byte is spliced through, the result is re-parsed and
    ///    cross-checked, and the replacement is atomic.
    ///
    /// Everything is per-user (HKCU + the user profile); no elevation.
    /// </summary>
    internal static class McpRegistrationService
    {
        internal const string InstallDirValueName = AddInServerContract.InstallDirValueName;
        internal const string AppKeyPath = AddInServerContract.AppKeyPath;

        /// <summary>Server name under <c>mcpServers</c>; matches what Phase 2 registered.</summary>
        internal const string ServerName = McpConfigEditor.ServerName;

        internal const string RelativeServerPath = McpClientRegistrar.InstalledServerRelativePath;

        internal const string DotnetRuntimeDownloadUrl = "https://dotnet.microsoft.com/download/dotnet/11.0";

        /// <summary>
        /// Brings every app to what OutlookAI Settings say (<see cref="McpClientReconciler"/>), and records
        /// each app's pass. The install folder is the one setup recorded and nothing else: with nobody asked
        /// first, a developer build must never register its own server. Never throws; null when the
        /// reconcile could not run at all. Call it off the UI thread: it runs RegisterAI, about a second
        /// when nothing needs writing and up to half a minute at worst, and at an Outlook start where the mail
        /// server's .NET runtime is missing it first waits for the download of that.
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
        /// The add-in's second startup marker, <c>HKCU\Software\OutlookAI\Mcp\LastReconcileUtc</c>, written
        /// at every Outlook start once the apps' reconcile is done, failed or not. Nothing in the product
        /// reads it; the testbed's <c>Install-OutlookAIAddIn.ps1</c> tells by it that the add-in started,
        /// beside the tuning reconcile's marker. The add-in's own registration reconcile wrote it, with its
        /// status, until 2026-12-15.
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
        /// The command a manual <c>claude mcp add</c> would need, for the settings dialog's
        /// copy button. The portable <c>${LOCALAPPDATA}</c> spelling when this machine's
        /// install is in the default place, the resolved path otherwise; "" when no server
        /// was found.
        /// </summary>
        internal static string ResolvePreferredCommand()
        {
            try
            {
                string serverPath = ResolveInstalledServerPath();
                if (serverPath == null)
                    return "";
                return McpConfigEditor.PreferredCommand(serverPath, McpConfigEditor.ProcessEnvironmentLookup());
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP preferred command: " + ex.Message);
                return "";
            }
        }

        /// <summary>
        /// Writes (or merges into) <c>.mcp.json</c> in <paramref name="folderPath"/> so this
        /// one project gets the mail server. Never throws.
        ///
        /// Merge, never overwrite: other servers and every other byte survive, and a file that
        /// does not parse is refused outright rather than replaced. Nothing here approves the
        /// server for the project — Claude Code asks the user on first use of that folder, and
        /// answering that prompt on their behalf is not ours to do.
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

                // Whether the file is THERE is as load-bearing as what it says: only a
                // genuinely absent one may be created from scratch. See
                // McpConfigEditor.ExistsButReadsEmpty.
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

                // Already exactly right: no write, no backup churn, no pointless source-control diff.
                if (string.Equals(updated, raw, StringComparison.Ordinal))
                    return true;

                string writeError;
                if (!TryWriteAtomically(configPath, updated, false, out writeError))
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

        /// <summary>
        /// How far up from this assembly to look for {app}\McpServer\. An installed add-in
        /// lives under {app}\Application Files\OutlookAI_x_y_z_w\, which is two levels, and a
        /// developer build sits somewhere else again - so this is a search bound rather than a
        /// statement about the layout. Running out of levels returns null, which every caller
        /// already handles as "no server installed".
        /// </summary>
        private const int ServerSearchParentLevels = 4;

        /// <summary>
        /// The installed server executable, or null when there isn't one. Prefers the install
        /// directory the installer recorded; falls back to walking up from this assembly, at
        /// most <see cref="ServerSearchParentLevels"/> levels.
        /// </summary>
        internal static string ResolveInstalledServerPath()
        {
            try
            {
                string installDir = ReadAppString(InstallDirValueName);
                if (!string.IsNullOrEmpty(installDir))
                {
                    string candidate = Path.Combine(installDir, RelativeServerPath);
                    if (File.Exists(candidate))
                        return Path.GetFullPath(candidate);
                }

                string dir = Path.GetDirectoryName(typeof(McpRegistrationService).Assembly.Location);
                for (int i = 0; i < ServerSearchParentLevels && !string.IsNullOrEmpty(dir); i++)
                {
                    string candidate = Path.Combine(dir, RelativeServerPath);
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
        /// Reads a config file, waiting out the brief window in which it reads as nothing.
        ///
        /// The CLI truncates the file and then flushes its new content; the shared read below
        /// can land in between and come back with zero bytes. Every caller already refuses to
        /// write in that case, so this only turns a refusal into a normal reconcile — and it
        /// cannot mask a genuinely empty file, because that one still reads empty after the
        /// last attempt and the refusal stands either way. Bounded at
        /// <see cref="EmptyReadAttempts"/> attempts (~100 ms worst case, and only when the
        /// file really is reading empty) because this also runs on the settings dialog's
        /// thread.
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
                    // A retry that fails tells us nothing new: keep the empty read we already
                    // have and let the caller refuse, rather than turning a settled "cannot
                    // read this" into a different error.
                    System.Diagnostics.Debug.WriteLine("config re-read: " + ex.Message);
                    break;
                }
            }

            return text;
        }

        /// <summary>
        /// Reads a config the Claude Code CLI may be holding open — hence
        /// <see cref="FileShare.ReadWrite"/>, which <see cref="File.ReadAllText(string)"/>
        /// does not grant.
        /// </summary>
        private static string ReadShared(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = new StreamReader(stream))
            {
                return reader.ReadToEnd();
            }
        }

        /// <summary>
        /// Writes via a sibling temp file and <see cref="File.Replace(string,string,string)"/>,
        /// which swaps the file in one operation and leaves the previous content as a backup.
        /// A half-written config is therefore not reachable even if the machine dies mid-write.
        ///
        /// <paramref name="keepBackup"/> keeps the previous content beside the file. A project's
        /// <c>.mcp.json</c>, the one file written here since 2026-12-15, passes false: that file
        /// lives in source control, which is a better undo than a stray sibling file would be —
        /// so the backup is deleted once the swap has succeeded, having already done its job of
        /// covering the swap itself.
        /// </summary>
        private static bool TryWriteAtomically(string targetPath, string content, bool keepBackup, out string error)
        {
            error = null;
            string dir = Path.GetDirectoryName(targetPath);
            string name = Path.GetFileName(targetPath);
            string temp = Path.Combine(dir, name + ".outlookai-new");
            string backup = Path.Combine(dir, name + ".outlookai-backup");

            try
            {
                // No BOM: the CLI reads these files as plain UTF-8.
                File.WriteAllText(temp, content, new UTF8Encoding(false));

                if (File.Exists(targetPath))
                    File.Replace(temp, targetPath, backup, true);
                else
                    File.Move(temp, targetPath);

                if (!keepBackup)
                {
                    try { if (File.Exists(backup)) File.Delete(backup); }
                    catch (Exception ex) { System.Diagnostics.Debug.WriteLine("backup cleanup: " + ex.Message); }
                }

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

        // ===== Registry =====

        private static string ReadAppString(string valueName)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(AppKeyPath))
            {
                if (key == null)
                    return null;
                return key.GetValue(valueName) as string;
            }
        }

    }
}
