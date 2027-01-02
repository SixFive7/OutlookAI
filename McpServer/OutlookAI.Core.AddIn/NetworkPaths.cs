// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The check that comes before the first question about a file that an AI named: an attachment, the photo of a contact, a
    /// picture for a signature. A path can lead to another computer, and Windows then connects to that computer and offers it the
    /// person's sign-in, also when it only asks whether the file is there. So a path to a computer that Windows does not count
    /// among the person's own network is refused on its text alone.
    /// <para>
    /// A mapped drive is a drive here: the person connected it. A computer's name without a dot is one of the own network:
    /// Windows looks for such a name nowhere else.
    /// </para>
    /// </summary>
    internal static class NetworkPaths
    {
        /// <summary>This PC itself and its Linux systems. Not every Windows counts the first among the own network, and none a name with a dot.</summary>
        private static readonly string[] OnThisPc = { "localhost", "wsl.localhost", "wsl$" };

        /// <summary><c>URLZONE_LOCAL_MACHINE</c>, <c>URLZONE_INTRANET</c> and <c>URLZONE_TRUSTED</c>.</summary>
        private static readonly int[] OwnZones = { 0, 1, 2 };

        /// <summary>
        /// Why nothing may be asked about the file at <paramref name="path"/>, as words that follow the path; null when it may. A
        /// path that does not say by itself where it starts is refused too, because the folder that is current here is nobody's.
        /// </summary>
        public static string? WhyNotAsked(string path)
        {
            // Again on the full path that Windows makes of it, which can lead elsewhere: \\.\C:\..\UNC\server\share is a share.
            return WhyNotAskedByText(path) ?? WhyNotAskedByText(Path.GetFullPath(path));
        }

        private static string? WhyNotAskedByText(string path)
        {
            string text = path.Replace('/', '\\');
            if (WindowsFileNames.IsDeviceNamespacePath(text))
            {
                text = text.Substring(4);
                if (text.StartsWith(@"UNC\", StringComparison.OrdinalIgnoreCase))
                {
                    text = @"\\" + text.Substring(4);
                }
                else if (!WindowsFileNames.StartsWithDrive(text))
                {
                    return "is a device path that names no file on a drive - give the file's ordinary path";
                }
            }

            if (WindowsFileNames.StartsWithDrive(text))
            {
                return null;
            }

            if (!text.StartsWith(@"\\", StringComparison.Ordinal))
            {
                return "is not a full path: it starts from whatever drive or folder is current here - give the path from its drive letter on";
            }

            string computer = text.TrimStart('\\').Split('\\')[0];
            return OnThisPc.Contains(computer, StringComparer.OrdinalIgnoreCase) || OwnZones.Contains(ZoneOf(computer))
                ? null
                : "is on '" + computer + "', a computer that Windows does not count among the user's own network, so nothing was asked of "
                    + "it - copy the file to this PC and give the path of the copy, or let the user add that computer to the local "
                    + "intranet sites in Windows' Internet Options";
        }

        /// <summary>The zone Windows gives a computer by its name alone; -1 when it gives none. Nothing is sent to it.</summary>
        private static int ZoneOf(string computer)
        {
            if (CoInternetCreateSecurityManager(IntPtr.Zero, out IInternetSecurityManager? manager, 0) != 0 || manager == null)
            {
                return -1;
            }

            try
            {
                return manager.MapUrlToZone(@"\\" + computer + @"\", out int zone, NoLookIntoTheFile | NamesWithoutADotAreNear) == 0 ? zone : -1;
            }
            finally
            {
                _ = Marshal.ReleaseComObject(manager);
            }
        }

        /// <summary><c>MUTZ_NOSAVEDFILECHECK</c>: without it Windows may open the file to see where it came from.</summary>
        private const int NoLookIntoTheFile = 0x0001;

        /// <summary>
        /// <c>MUTZ_FORCE_INTRANET_FLAGS</c>: a PC that is in no company's domain counts a computer at home among the internet
        /// without it.
        /// </summary>
        private const int NamesWithoutADotAreNear = 0x2000;

        [DllImport("urlmon.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern int CoInternetCreateSecurityManager(IntPtr serviceProvider, out IInternetSecurityManager? manager, int reserved);

        /// <summary>The first three of its methods, in their order; the others are not used.</summary>
        [ComImport]
        [Guid("79EAC9EE-BAF9-11CE-8C82-00AA004BA90B")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IInternetSecurityManager
        {
            [PreserveSig]
            int SetSecuritySite(IntPtr site);

            [PreserveSig]
            int GetSecuritySite(out IntPtr site);

            [PreserveSig]
            int MapUrlToZone([MarshalAs(UnmanagedType.LPWStr)] string url, out int zone, int flags);
        }
    }
}
