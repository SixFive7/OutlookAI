// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The <c>.mcp.json</c> of one project, which a button in OutlookAI Settings puts the mail server in. This reads and writes the
    /// file; <see cref="McpConfigEditor"/> makes its text.
    /// </summary>
    public static class McpProjectConfig
    {
        private const int EmptyReadAttempts = 3;
        private const int EmptyReadPauseMs = 50;

        private static readonly byte[] Utf8Mark = { 0xEF, 0xBB, 0xBF };

        /// <summary>
        /// Puts the mail server at <paramref name="serverPath"/> into the <c>.mcp.json</c> of <paramref name="folderPath"/>, for that
        /// project alone, beside the servers and settings that are there. A file that does not parse, or is no UTF-8, is refused. Claude
        /// Code asks the person to approve the server when it first uses it in that folder; that question is theirs to answer. Never
        /// throws.
        /// </summary>
        public static bool TryAddServer(string folderPath, string serverPath, out string configPath, out string error)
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

                string command = McpConfigEditor.PreferredCommand(serverPath, McpConfigEditor.ProcessEnvironmentLookup());
                configPath = Path.Combine(folderPath, McpConfigEditor.ProjectConfigFileName);

                // Only a file that is not there may be made from nothing: one that reads empty may be one that is just being written
                // (McpConfigEditor.ExistsButReadsEmpty).
                bool fileExists = File.Exists(configPath);
                string raw = "";
                bool hasMark = false;
                if (fileExists)
                {
                    try
                    {
                        raw = Text(ReadSettled(configPath), out hasMark);
                    }
                    catch (DecoderFallbackException)
                    {
                        // Read as if it were, each such character would become another one in the file that is written.
                        error = Unchanged + "it is not written in UTF-8. Save it in UTF-8 first.";
                        return false;
                    }
                    catch (Exception ex)
                    {
                        error = "Could not read the existing " + McpConfigEditor.ProjectConfigFileName + ": " + ex.Message;
                        return false;
                    }
                }

                if (!McpConfigEditor.TryBuildProjectConfig(raw, fileExists, command, out string updated, out string buildError))
                {
                    error = Unchanged + buildError + ".";
                    return false;
                }

                // Already right: no write, so no change in source control.
                if (string.Equals(updated, raw, StringComparison.Ordinal))
                    return true;

                string? writeError = Write(configPath, updated, hasMark);
                if (writeError != null)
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

        private const string Unchanged = "OutlookAI did not change the existing " + McpConfigEditor.ProjectConfigFileName + ": ";

        /// <summary>
        /// Reads the file, and again while it reads empty: Claude Code empties it before it writes it, and a read in between finds
        /// nothing. The caller refuses one that stays empty. About 100 ms at most, because the settings window waits for it.
        /// </summary>
        private static byte[] ReadSettled(string path)
        {
            byte[] bytes = ReadShared(path);

            for (int attempt = 1; attempt < EmptyReadAttempts && bytes.All(b => b <= ' '); attempt++)
            {
                Thread.Sleep(EmptyReadPauseMs);
                try
                {
                    bytes = ReadShared(path);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    // The empty read stands, and the caller refuses it.
                    Debug.WriteLine("config re-read: " + ex.Message);
                    break;
                }
            }

            return bytes;
        }

        /// <summary>Reads a file that Claude Code may have open for writing, which <see cref="File.ReadAllBytes(string)"/> cannot.</summary>
        private static byte[] ReadShared(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var bytes = new MemoryStream())
            {
                stream.CopyTo(bytes);
                return bytes.ToArray();
            }
        }

        /// <summary>The bytes as text. Throws where they are no UTF-8.</summary>
        /// <param name="hasMark">Whether they begin with the mark of UTF-8, which the file then keeps.</param>
        private static string Text(byte[] bytes, out bool hasMark)
        {
            hasMark = bytes.Take(Utf8Mark.Length).SequenceEqual(Utf8Mark);
            int from = hasMark ? Utf8Mark.Length : 0;
            return new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes, from, bytes.Length - from);
        }

        /// <summary>
        /// Writes a new file beside the old one and swaps the two, so that the file is never half written. The copy of the old one that
        /// the swap leaves is deleted.
        /// </summary>
        /// <returns>Null, or why it was not written.</returns>
        private static string? Write(string path, string content, bool withMark)
        {
            string temp = path + ".outlookai-new";
            string backup = path + ".outlookai-backup";

            try
            {
                File.WriteAllText(temp, content, new UTF8Encoding(withMark));

                if (File.Exists(path))
                    File.Replace(temp, path, backup, true);
                else
                    File.Move(temp, path);

                try { File.Delete(backup); }
                catch (Exception ex) { Debug.WriteLine("backup cleanup: " + ex.Message); }

                return null;
            }
            catch (Exception ex)
            {
                try { File.Delete(temp); }
                catch { }
                return ex.Message;
            }
        }
    }
}
