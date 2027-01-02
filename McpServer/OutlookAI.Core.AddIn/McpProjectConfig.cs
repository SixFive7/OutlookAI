// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The <c>.mcp.json</c> of one project, which a button in OutlookAI Settings puts the mail server in. This reads and writes the
    /// file; <see cref="McpConfigEditor"/> makes its text.
    /// </summary>
    public static class McpProjectConfig
    {
        private static readonly byte[] Utf8Mark = { 0xEF, 0xBB, 0xBF };

        private const string Unchanged = "OutlookAI did not change the existing " + McpConfigEditor.ProjectConfigFileName + ": ";

        /// <summary>
        /// Puts the mail server at <paramref name="serverPath"/> into the <c>.mcp.json</c> of <paramref name="folderPath"/>, for that
        /// project alone, beside the servers and settings that are there. Claude Code asks the person to approve the server when it
        /// first uses it in that folder; that question is theirs to answer. Never throws.
        /// </summary>
        /// <param name="folderPath">The project's folder.</param>
        /// <param name="serverPath">The mail server's program.</param>
        /// <param name="configPath">The file.</param>
        /// <param name="command">The command of the entry that the file has now.</param>
        /// <param name="error">Why the file is as it was.</param>
        public static bool TryAddServer(string folderPath, string serverPath, out string configPath, out string command, out string error)
        {
            return TryAddServer(folderPath, serverPath, () => { }, out configPath, out command, out error);
        }

        /// <summary>The same, for a test that does something between the reading and the writing.</summary>
        internal static bool TryAddServer(string folderPath, string serverPath, Action onceRead, out string configPath, out string command, out string error)
        {
            configPath = "";
            command = "";
            error = "";

            try
            {
                if (string.IsNullOrEmpty(folderPath) || !Directory.Exists(folderPath))
                {
                    error = "That folder no longer exists.";
                    return false;
                }

                configPath = Path.Combine(folderPath, McpConfigEditor.ProjectConfigFileName);

                // Held from the reading to the writing. Nobody else writes to it in between, so what is written is what was read with our
                // entry in it. And it cannot be had while another program writes it, which begins with emptying it.
                using (var file = new FileStream(configPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read))
                {
                    var read = new MemoryStream();
                    file.CopyTo(read);
                    byte[] before = read.ToArray();
                    int mark = before.Take(Utf8Mark.Length).SequenceEqual(Utf8Mark) ? Utf8Mark.Length : 0;
                    string raw = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(before, mark, before.Length - mark);
                    onceRead();

                    string localAppData = Environment.GetEnvironmentVariable("LOCALAPPDATA") ?? "";
                    if (!McpConfigEditor.TryBuildProjectConfig(raw, serverPath, localAppData, out string updated, out command, out string buildError))
                    {
                        error = Unchanged + buildError + ".";
                        return false;
                    }

                    // Already there: no write, so no change in source control.
                    if (updated == raw)
                        return true;

                    byte[] after = before.Take(mark).Concat(Encoding.UTF8.GetBytes(updated)).ToArray();
                    // First the length: on a disk that is full this fails, with the file as it was.
                    file.SetLength(after.Length);
                    file.Position = 0;
                    file.Write(after, 0, after.Length);
                    return true;
                }
            }
            catch (DecoderFallbackException)
            {
                // Read as if it were, each such character would become another one in the file that is written.
                error = Unchanged + "it is not written in UTF-8. Save it in UTF-8 first.";
                return false;
            }
            catch (Exception ex)
            {
                error = "Could not write " + configPath + ": " + ex.Message;
                return false;
            }
        }
    }
}
