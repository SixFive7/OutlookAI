// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// THE COPY OF CLAUDE CODE'S CONFIGURATION THAT v3.1.0.325 LEFT. That version wrote OutlookAI's entry into
    /// <c>.claude.json</c> itself and kept the file it replaced beside it: a full copy, so it can hold other programs' keys.
    /// Nothing reads it and no later version writes it. It goes once OutlookAI is registered in Claude Code by RegisterAI
    /// (<see cref="McpClientReconciler"/>), decided by the maintainer 2026-12-28 (question 289 (a)); while Claude Code is
    /// switched off, is not there or does not take the entry, it stays.
    /// </summary>
    public static class OldClaudeConfigCopy
    {
        /// <summary>The one name it ever had.</summary>
        public const string FileName = ".claude.json.outlookai-backup";

        /// <summary>
        /// Where it is: in the user folder of the account this process runs as, the one that is being registered.
        /// v3.1.0.325 asked for that folder in the same way and never looked at <c>CLAUDE_CONFIG_DIR</c>.
        /// </summary>
        public static string UserFolder
        {
            get { return Environment.GetFolderPath(Environment.SpecialFolder.UserProfile); }
        }

        /// <summary>
        /// Deletes the file of that name directly in <paramref name="userFolder"/>, and nothing else. One that cannot be
        /// deleted stays, and the next pass that registers tries again. Never throws.
        /// </summary>
        public static void DeleteFrom(string userFolder)
        {
            // Windows gives "" for a folder it does not know, and then the name alone would mean the working directory.
            if (!Path.IsPathRooted(userFolder))
                return;

            try
            {
                File.Delete(Path.Combine(userFolder, FileName));
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("Claude Code's old copy: " + ex.Message);
            }
        }
    }
}
