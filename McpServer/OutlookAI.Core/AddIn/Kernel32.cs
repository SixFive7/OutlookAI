// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Closing a process or a thread handle, which <see cref="ProcessStamp"/> and the start observer do, declared
    /// once (the code-sharing refactor's S5a, Q154). The current process's id is <see cref="NativeWindows"/>', whose
    /// window calls need it too.
    /// </summary>
    internal static class Kernel32
    {
        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool CloseHandle(IntPtr handle);
    }
}
