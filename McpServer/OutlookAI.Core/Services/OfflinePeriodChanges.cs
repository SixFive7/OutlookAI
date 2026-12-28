using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;

using Microsoft.Win32;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The accounts whose offline period OutlookAI set while Outlook was running. The profile says "All" from the moment it is
    /// written and Outlook reads it when it starts: without this note a search would call the mailbox complete while its older
    /// mail is still on the server only.
    /// </summary>
    public interface IOfflinePeriodChanges
    {
        /// <summary>Notes the change of this account's period, before it is made. Throws when it cannot be noted.</summary>
        void Note(string accountAddress);

        /// <summary>The accounts whose change the Outlook that runs now has not taken over. Throws when they do not read.</summary>
        IReadOnlyCollection<string> NotTakenOver();
    }

    /// <summary>
    /// The notes in the registry, shared by every mail server of the user: one value per account, named by its address, that
    /// holds the Outlook which was running (<see cref="ProcessStamp"/>). Once that one has ended the note says nothing.
    /// </summary>
    public sealed class OfflinePeriodChanges : IOfflinePeriodChanges
    {
        /// <summary>The key, under HKEY_CURRENT_USER.</summary>
        public const string KeyPath = AddInServerContract.AppKeyPath + @"\Search\OfflinePeriodChanged";

        /// <inheritdoc/>
        public void Note(string accountAddress)
        {
            if (string.IsNullOrWhiteSpace(accountAddress))
            {
                throw new ArgumentNullException(nameof(accountAddress));
            }

            string running = RunningNow();
            using RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyPath)
                ?? throw new InvalidOperationException("The registry key could not be made: " + KeyPath);
            foreach (string over in key.GetValueNames().Where(name => !AnyRuns(key.GetValue(name) as string)).ToList())
            {
                key.DeleteValue(over, throwOnMissingValue: false);
            }

            // With no Outlook running, the next one reads the new period.
            if (running.Length > 0)
            {
                key.SetValue(accountAddress.Trim(), running, RegistryValueKind.String);
            }
        }

        /// <inheritdoc/>
        public IReadOnlyCollection<string> NotTakenOver()
        {
            using RegistryKey? key = Registry.CurrentUser.OpenSubKey(KeyPath, writable: false);
            return key == null
                ? Array.Empty<string>()
                : key.GetValueNames().Where(name => AnyRuns(key.GetValue(name) as string)).ToList();
        }

        /// <summary>This session's Outlooks as "pid@ticks", with a space between two: one that is closing can stand beside a new one.</summary>
        private static string RunningNow()
        {
            Process[] outlooks = OutlookProcesses.InThisSession();
            try
            {
                return string.Join(" ", outlooks.Select(o => (ProcessStamp.Of(o) ?? new ProcessStamp(o.Id, 0)).ToString()));
            }
            finally
            {
                foreach (Process outlook in outlooks)
                {
                    outlook.Dispose();
                }
            }
        }

        private static bool AnyRuns(string? noted)
        {
            return noted != null && noted.Split(' ').Any(stamp => ProcessStamp.TryParse(stamp) is ProcessStamp outlook && ProcessStamp.IsRunning(outlook));
        }
    }
}
