// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The empty folder a pane request runs Claude Code in, because Claude Code loads instructions, settings, hooks and
    /// servers from the folder it is started in, without asking when it runs like this. It is a folder of OutlookAI's
    /// own under <see cref="SharedState.Root"/>, used only while it is a real folder with nothing in it. One that is
    /// not is left alone, and the next name is used: a hook of the person's own can leave a file in each of them.
    /// </summary>
    public static class ClaudeWorkFolder
    {
        private const string Name = "claude-work";
        private const int Names = 9;

        /// <summary>The folder, made when it is not there.</summary>
        /// <exception cref="IOException">No folder could be made or used.</exception>
        public static string Prepare()
        {
            return Prepare(SharedState.Root);
        }

        internal static string Prepare(string root)
        {
            string why = "";
            for (int i = 1; i <= Names + 1; i++)
            {
                string folder = Path.Combine(root, i == 1 ? Name : Name + "-" + (i <= Names ? i.ToString() : Guid.NewGuid().ToString("N")));
                try
                {
                    Directory.CreateDirectory(folder);
                    if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) == 0
                        && !Directory.EnumerateFileSystemEntries(folder).Any())
                        return folder;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    // A file of that name, or a folder that cannot be read: the next name.
                    why = ex.Message;
                }
            }

            throw new IOException("OutlookAI could not make a folder to run Claude Code in, under " + root
                + ". Check that you can write there, and try again. Windows says: " + why);
        }
    }
}
