using System;
using System.IO;
using System.Text;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The temporary .htm file an HTML draft body passes through on its way into Word: Word's
    /// <c>InsertFile</c> reads it, and it is deleted straight after.
    /// <para>
    /// One of the vetted wrappers of <c>Tools/Build/RiskyCalls.targets</c>, the classes that alone
    /// may write, copy, move or delete files. What it is handed is HTML, never a path: it writes
    /// only <c>draft-body-&lt;new GUID&gt;.htm</c> files in <see cref="Folder"/>, and it deletes only
    /// files with such a name in that folder, whatever path it is asked to delete.
    /// </para>
    /// </summary>
    internal static class DraftBodyFile
    {
        private const string Prefix = "draft-body-";
        private const string Extension = ".htm";
        private const int GuidDigits = 32;

        /// <summary>
        /// %LOCALAPPDATA%\OutlookAI\tmp: under the shared state root (v3.MD section 0.5.2), never in a
        /// mailbox path.
        /// </summary>
        internal static string Folder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OutlookAI",
            "tmp");

        /// <summary>
        /// Writes the fragment as a self-contained utf-8 .htm file for Word's converter and returns its
        /// path. A trailing empty paragraph is added when a signature/quote region follows, so Word
        /// cannot merge the last body paragraph into it. First removes the bodies a crashed run left
        /// behind, an hour old or older.
        /// </summary>
        internal static string Write(string html, bool hasBoundary)
        {
            string folder = Folder;
            Directory.CreateDirectory(folder);
            PurgeStale(folder);

            string path = Path.Combine(folder, Prefix + Guid.NewGuid().ToString("N") + Extension);
            string document = Services.SignatureManager.EnsureHtmlDocument(html + (hasBoundary ? "\r\n<p>&nbsp;</p>" : string.Empty));
            File.WriteAllText(path, document, new UTF8Encoding(false));
            return path;
        }

        /// <summary>
        /// Deletes a body <see cref="Write"/> made, best effort: a file Windows will not let go of
        /// now is removed by a later <see cref="Write"/>, once it is an hour old. A path that is not
        /// one of these bodies is left alone.
        /// </summary>
        internal static void Delete(string path)
        {
            if (!IsBody(path))
            {
                return;
            }

            try
            {
                File.Delete(path);
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

        /// <summary>Whether <paramref name="path"/> names a body: draft-body-&lt;32 hex digits&gt;.htm in <see cref="Folder"/>.</summary>
        internal static bool IsBody(string path)
        {
            string name = Path.GetFileName(path) ?? string.Empty;
            if (name.Length != Prefix.Length + GuidDigits + Extension.Length
                || !name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase)
                || !name.EndsWith(Extension, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            for (int i = Prefix.Length; i < Prefix.Length + GuidDigits; i++)
            {
                if (!Uri.IsHexDigit(name[i]))
                {
                    return false;
                }
            }

            try
            {
                string? folder = Path.GetDirectoryName(Path.GetFullPath(path));
                return string.Equals(folder, Path.GetFullPath(Folder), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is PathTooLongException || ex is System.Security.SecurityException)
            {
                return false;
            }
        }

        /// <summary>Best-effort cleanup of the bodies a crashed run could have left behind.</summary>
        private static void PurgeStale(string folder)
        {
            try
            {
                DateTime cutoff = DateTime.UtcNow.AddHours(-1);
                foreach (string stale in Directory.GetFiles(folder, Prefix + "*" + Extension))
                {
                    if (IsBody(stale) && File.GetLastWriteTimeUtc(stale) < cutoff)
                    {
                        File.Delete(stale);
                    }
                }
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }
}
