// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// WHETHER SETUP OR THE UNINSTALLER IS AT WORK FOR THIS USER RIGHT NOW: the one signal the add-in and the mail server
    /// have that OutlookAI is being replaced or removed under them. Both hold the mutex <see cref="MutexName"/> from
    /// their first moment to their end (<c>Installer.iss</c>: <c>SetupMutex</c>, and <c>InitializeUninstall</c>).
    /// <para>
    /// <b>One name, in this Windows session.</b> Setup installs for one user and makes the mutex without a prefix, which is
    /// the session's; nothing ever made one under <c>Global\</c>. <c>Tools/Checks/check-pinned-constants.ps1</c> holds the
    /// name to the script's: with another one here the add-in would start its work in the middle of an update, and no error
    /// would say so.
    /// </para>
    /// </summary>
    public static class InstallerRunning
    {
        /// <summary>The mutex's name, which <c>Installer.iss</c> writes too.</summary>
        public const string MutexName = "OutlookAISetup";

        /// <summary>Whether it is held. Never throws.</summary>
        public static bool Now()
        {
            return Now(MutexName);
        }

        /// <summary>The same for a name of a test's own.</summary>
        public static bool Now(string name)
        {
            Mutex? mutex = null;
            try
            {
                return Mutex.TryOpenExisting(name, out mutex);
            }
            catch (UnauthorizedAccessException)
            {
                // It is there and this process may not open it: a setup that runs as administrator.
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
