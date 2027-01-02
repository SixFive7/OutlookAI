// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Closing a handle of a process or a thread. The id of this process is in <see cref="NativeWindows"/>, whose window
    /// calls need it too.
    /// </summary>
    internal static class Kernel32
    {
        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool CloseHandle(IntPtr handle);
    }
}
