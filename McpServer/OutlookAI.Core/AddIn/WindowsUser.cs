// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Principal;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The Windows user this process runs as.</summary>
    public static class WindowsUser
    {
        /// <summary>Their SID, which is the same in every session of theirs and in a process run as administrator.</summary>
        public static string Sid()
        {
            using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
                return identity.User!.Value;
        }
    }
}
