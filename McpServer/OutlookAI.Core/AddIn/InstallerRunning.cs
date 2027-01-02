// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Whether setup or the uninstaller is at work for this user now, and OutlookAI is being replaced or removed under the add-in and
    /// the mail server. Both hold the mutex <see cref="MutexName"/> from beginning to end (<c>Installer.iss</c>: <c>SetupMutex</c>, and
    /// <c>InitializeUninstall</c>).
    /// <para>
    /// The name has no prefix, so it counts within this Windows session, as setup makes it.
    /// <c>Tools/Checks/check-pinned-constants.ps1</c> holds it to the script's: with another name here the add-in would start its work in
    /// the middle of an update, and no error would say so.
    /// </para>
    /// </summary>
    public static class InstallerRunning
    {
        /// <summary>The mutex's name, as in <c>Installer.iss</c>.</summary>
        public const string MutexName = "OutlookAISetup";

        /// <summary>Whether it is held. Never throws.</summary>
        public static bool Now()
        {
            return Now(MutexName);
        }

        /// <summary>The same for another name, as a test has.</summary>
        public static bool Now(string name)
        {
            Mutex? mutex = null;
            try
            {
                return Mutex.TryOpenExisting(name, out mutex);
            }
            catch (UnauthorizedAccessException)
            {
                // It is there, and this process may not open it: a setup that runs as administrator.
                return true;
            }
            catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
            {
                // Another kind of object has the name, so it is not setup's.
                return false;
            }
            finally
            {
                mutex?.Dispose();
            }
        }
    }
}
