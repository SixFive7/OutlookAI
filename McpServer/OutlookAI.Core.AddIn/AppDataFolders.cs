// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The two folders of a user's profile that OutlookAI builds paths in. Each is a whole path, or an <see cref="IOException"/>:
    /// Windows gives an empty text for one it does not find, and a path built on that is in whatever folder the program was
    /// started in, where others may read a signature or the audit log.
    /// </summary>
    public static class AppDataFolders
    {
        /// <summary><c>%LOCALAPPDATA%</c>.</summary>
        public static string Local => WholePath(Ask(Environment.SpecialFolder.LocalApplicationData), "%LOCALAPPDATA%");

        /// <summary><c>%APPDATA%</c>.</summary>
        public static string Roaming => WholePath(Ask(Environment.SpecialFolder.ApplicationData), "%APPDATA%");

        /// <summary>
        /// Windows is not asked to look whether the folder is there: a folder on a server that is away keeps its path, and what
        /// is read or written in it then fails by its own name.
        /// </summary>
        private static string Ask(Environment.SpecialFolder folder) =>
            Environment.GetFolderPath(folder, Environment.SpecialFolderOption.DoNotVerify);

        /// <summary>What Windows gave for the folder called <paramref name="name"/>, when that is a whole path.</summary>
        internal static string WholePath(string? given, string name) =>
            !string.IsNullOrEmpty(given) && Path.IsPathRooted(given)
                ? given!
                : throw new DirectoryNotFoundException("Windows does not say where the folder " + name + " of this user is.");
    }
}
