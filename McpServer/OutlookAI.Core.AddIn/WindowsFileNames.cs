// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The names and paths Windows treats specially: device names, device-namespace paths, a ':' that names a stream,
    /// names that end in a dot or a space, and the longest ordinary path.
    /// <para>
    /// Device names, by Microsoft's "Naming Files, Paths, and Namespaces": CON, PRN, AUX, NUL, COM0 to COM9 and LPT0 to
    /// LPT9, in which the superscript digits 1, 2 and 3 count as digits, in any case, alone and before an extension:
    /// <c>NUL.txt</c> and <c>nul.tar.gz</c> are the NUL device too. Spaces at the end are dropped first, so <c>CON </c>
    /// is CON. <c>CONIN$</c> and <c>CONOUT$</c> open the console in the same way.
    /// </para>
    /// <para>
    /// On Windows 10 a file saved under such a name goes to the device or a port, and none is on the disk. Windows 11
    /// (10.0.26300) reads only NUL so when it stands in a folder. The documented rule is held to on every Windows, and
    /// Outlook itself refuses to attach a file called <c>CON.txt</c>.
    /// </para>
    /// </summary>
    public static class WindowsFileNames
    {
        /// <summary>The longest path Windows' ordinary file calls take - 260 with the terminating null.</summary>
        public const int MaxPathChars = 259;

        private static readonly string[] DeviceNames =
        {
            "CON", "PRN", "AUX", "NUL",
            "COM0", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "COM¹", "COM²", "COM³",
            "LPT0", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
            "LPT¹", "LPT²", "LPT³",
            "CONIN$", "CONOUT$",
        };

        /// <summary>
        /// True when Windows reads <paramref name="name"/> - one file or folder name, no separators -
        /// as a device: a device name alone, before an extension, or before trailing spaces.
        /// </summary>
        public static bool IsReservedDeviceName(string? name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            string stem = name!;
            int dot = stem.IndexOf('.');
            if (dot >= 0)
            {
                stem = stem.Substring(0, dot);
            }

            stem = stem.TrimEnd(' ');
            foreach (string device in DeviceNames)
            {
                if (string.Equals(stem, device, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// True when <paramref name="path"/> is written in Windows' device namespace: <c>\\?\</c> and <c>\??\</c>,
        /// which hand the rest to Windows untouched, and <c>\\.\</c>, with either separator, so <c>//?/</c> and
        /// <c>//./</c> too. Windows' own path rules do not apply after <c>\\?\</c> or <c>\??\</c>: a device name, a
        /// name that ends in a dot or a space, and a path longer than <see cref="MaxPathChars"/> are taken as written.
        /// A network share, <c>\\server\share</c>, is not one.
        /// </summary>
        public static bool IsDeviceNamespacePath(string? path)
        {
            if (path == null || path.Length < 4)
            {
                return false;
            }

            if (path[0] == '\\' && path[1] == '?' && path[2] == '?' && path[3] == '\\')
            {
                return true;
            }

            return IsSeparator(path[0]) && IsSeparator(path[1]) && (path[2] == '?' || path[2] == '.') && IsSeparator(path[3]);
        }

        /// <summary>
        /// True when <paramref name="path"/> holds a ':' other than the one after the drive letter of a full path
        /// (<c>C:\</c>). After a file or folder name it names an alternate data stream of it (<c>report.pdf:hidden</c>,
        /// <c>report.pdf::$DATA</c>), and <c>C:report.pdf</c> is a path relative to whatever folder is current on that
        /// drive. The drive is looked for at the start only, so a device-namespace path is to be given without its
        /// prefix.
        /// </summary>
        public static bool HasColonBeyondTheDrive(string path)
        {
            if (path == null)
            {
                throw new ArgumentNullException(nameof(path));
            }

            return path.IndexOf(':', StartsWithDrive(path) ? 2 : 0) >= 0;
        }

        /// <summary>
        /// True when <paramref name="name"/>, one file or folder name, ends in a dot or a space. Windows drops those
        /// from every name of an ordinary path, so a file made under such a name is not called that, and only a
        /// device-namespace path reaches one that is.
        /// </summary>
        public static bool EndsInDotOrSpace(string name)
        {
            if (name == null)
            {
                throw new ArgumentNullException(nameof(name));
            }

            return name.Length > 0 && (name[name.Length - 1] == '.' || name[name.Length - 1] == ' ');
        }

        /// <summary>
        /// True when <paramref name="path"/> starts at the root of a drive, as <c>C:\</c> and <c>c:/</c> do: a letter from A to
        /// Z and no other, a ':' and a separator.
        /// </summary>
        internal static bool StartsWithDrive(string path)
        {
            return path.Length >= 3 && ((path[0] >= 'A' && path[0] <= 'Z') || (path[0] >= 'a' && path[0] <= 'z'))
                && path[1] == ':' && IsSeparator(path[2]);
        }

        private static bool IsSeparator(char c)
        {
            return c == '\\' || c == '/';
        }
    }
}
