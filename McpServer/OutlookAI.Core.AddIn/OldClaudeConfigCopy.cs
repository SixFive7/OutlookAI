// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Deletes the copy of Claude Code's configuration that OutlookAI 3.1.0.325 left beside <c>.claude.json</c>. It is a full copy, so
    /// it can hold other programs' keys, and nothing reads it. It goes once RegisterAI has registered OutlookAI in Claude Code
    /// (<see cref="McpClientReconciler"/>); while Claude Code is switched off, is not there or does not take the entry, it stays.
    /// </summary>
    public static class OldClaudeConfigCopy
    {
        public const string FileName = ".claude.json.outlookai-backup";

        /// <summary>
        /// Where it is: the user folder of the account this runs as. 3.1.0.325 did not look at <c>CLAUDE_CONFIG_DIR</c>.
        /// </summary>
        public static string UserFolder
        {
            get { return Environment.GetFolderPath(Environment.SpecialFolder.UserProfile); }
        }

        /// <summary>
        /// Deletes the file of that name in <paramref name="userFolder"/>, and nothing else. One that cannot be deleted stays, and the
        /// next pass that registers tries again. Never throws.
        /// </summary>
        public static void DeleteFrom(string userFolder)
        {
            // Windows gives "" for a folder it does not know, and the name alone would then mean the working directory.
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
