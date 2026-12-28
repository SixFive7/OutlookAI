using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

using Microsoft.Win32;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>What is still to come of a mailbox whose offline period is All.</summary>
    public enum OfflinePeriodPhase
    {
        /// <summary>Nothing that is known of.</summary>
        Settled = 0,

        /// <summary>Outlook was restarted since the period became All, less than <see cref="OfflinePeriodHistory.OlderMailComesFor"/> ago.</summary>
        StillComing = 1,

        /// <summary>The Outlook that runs was running while the period was shorter, and it reads the period only when it starts.</summary>
        WaitsForRestart = 2,
    }

    /// <summary>The notes of <see cref="OfflinePeriodHistory"/>, which a test replaces.</summary>
    public interface IOfflinePeriodNotes
    {
        /// <summary>The note of one account; null when there is none. Throws when it does not read.</summary>
        string? Read(string account);

        /// <summary>Writes it, or takes it away for null. Throws when that fails.</summary>
        void Write(string account, string? note);
    }

    /// <summary>
    /// What became of the accounts' offline periods. The profile says "All" from the moment that is set, by hand or by
    /// <c>keep_all_mail</c>; Outlook reads it when it starts, and from then on fetches the older mail without a word on when it is
    /// done. So every look that sees a shorter period notes the Outlook that runs, and a later look that sees "All" knows by that
    /// whether Outlook was restarted since, and when. Not known is a period that was changed under an Outlook no look has seen
    /// it shorter in.
    /// </summary>
    public sealed class OfflinePeriodHistory
    {
        /// <summary>
        /// How long after the restart older mail counts as still coming. A choice, because Outlook does not say when it is done:
        /// 50 GB over a line of 10 Mbit/s takes 11 hours, and a PC is off at night.
        /// </summary>
        public static readonly TimeSpan OlderMailComesFor = TimeSpan.FromDays(3);

        /// <summary>Stands for the shared mailboxes, which can become whole by a setting of their own. No address looks like it.</summary>
        internal const string SharedMailboxes = "shared mailboxes";

        private const string RestartedAt = "restarted ";

        private readonly IOfflinePeriodNotes _notes;
        private readonly Lazy<IReadOnlyList<ProcessStamp>> _outlooks;
        private readonly DateTime _nowUtc;

        /// <summary>
        /// The history as one check goes by it. <paramref name="outlooks"/> gives the Outlooks of this session, and is asked once:
        /// one that is closing can stand beside a new one.
        /// </summary>
        public OfflinePeriodHistory(IOfflinePeriodNotes notes, Func<IReadOnlyList<ProcessStamp>> outlooks, DateTime nowUtc)
        {
            _notes = notes ?? throw new ArgumentNullException(nameof(notes));
            _outlooks = new Lazy<IReadOnlyList<ProcessStamp>>(outlooks);
            _nowUtc = nowUtc;
        }

        /// <summary>The history of this user on this PC.</summary>
        public static OfflinePeriodHistory OfThisPc() => new OfflinePeriodHistory(new OfflinePeriodNotes(), RunningOutlooks, DateTime.UtcNow);

        /// <summary>
        /// Takes one look at an account into account, and says what is still to come of its mail when its period is All. Throws when
        /// the note does not read.
        /// </summary>
        public OfflinePeriodPhase Look(string account, bool keepsAll)
        {
            string? note = _notes.Read(account);
            if (!keepsAll)
            {
                Keep(account, note, RunningNow());
                return OfflinePeriodPhase.Settled;
            }

            if (note == null)
            {
                return OfflinePeriodPhase.Settled;
            }

            DateTime? restarted = RestartIn(note);
            if (restarted == null)
            {
                if (_outlooks.Value.Any(outlook => note.Split(' ').Contains(outlook.ToString(), StringComparer.Ordinal)))
                {
                    return OfflinePeriodPhase.WaitsForRestart;
                }

                long started = _outlooks.Value.Select(outlook => outlook.StartedUtcTicks).DefaultIfEmpty(0).Max();
                restarted = started == 0 ? _nowUtc : new DateTime(started, DateTimeKind.Utc);
                Keep(account, note, RestartedAt + restarted.Value.Ticks.ToString(CultureInfo.InvariantCulture));
            }

            if (_nowUtc - restarted.Value < OlderMailComesFor)
            {
                return OfflinePeriodPhase.StillComing;
            }

            Keep(account, note, null);
            return OfflinePeriodPhase.Settled;
        }

        /// <summary>
        /// Notes that the period of this account is about to become All under the Outlook that runs. Throws when it cannot be noted:
        /// without it a search would call the mailbox complete while its older mail is still on the server only.
        /// </summary>
        public void Note(string account) => _notes.Write(account, RunningNow());

        /// <summary>Best effort, for a look: a note that cannot be written leaves things as they were known.</summary>
        private void Keep(string account, string? before, string? note)
        {
            if (note == before)
            {
                return;
            }

            try
            {
                _notes.Write(account, note);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                Debug.WriteLine("OfflinePeriodHistory.Keep: " + ex.Message);
            }
        }

        private string RunningNow() => string.Join(" ", _outlooks.Value.Select(outlook => outlook.ToString()));

        private static DateTime? RestartIn(string note)
        {
            return note.StartsWith(RestartedAt, StringComparison.Ordinal)
                && long.TryParse(note.Substring(RestartedAt.Length), NumberStyles.None, CultureInfo.InvariantCulture, out long ticks)
                && ticks <= DateTime.MaxValue.Ticks
                    ? new DateTime(ticks, DateTimeKind.Utc)
                    : (DateTime?)null;
        }

        private static IReadOnlyList<ProcessStamp> RunningOutlooks()
        {
            Process[] outlooks = OutlookProcesses.InThisSession();
            try
            {
                return outlooks.Select(o => ProcessStamp.Of(o) ?? new ProcessStamp(o.Id, 0)).ToList();
            }
            finally
            {
                foreach (Process outlook in outlooks)
                {
                    outlook.Dispose();
                }
            }
        }
    }

    /// <summary>
    /// The notes in the registry, shared by every mail server of the user: one value per account, named by its address. While its
    /// period is shorter than All it names the Outlook that runs (<see cref="ProcessStamp"/>); after that, when Outlook was restarted.
    /// </summary>
    public sealed class OfflinePeriodNotes : IOfflinePeriodNotes
    {
        /// <summary>The key, under HKEY_CURRENT_USER.</summary>
        public const string KeyPath = AddInServerContract.AppKeyPath + @"\Search\OfflinePeriods";

        /// <inheritdoc/>
        public string? Read(string account)
        {
            using RegistryKey? key = Registry.CurrentUser.OpenSubKey(KeyPath, writable: false);
            return key?.GetValue(NameOf(account)) as string;
        }

        /// <inheritdoc/>
        public void Write(string account, string? note)
        {
            using RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyPath)
                ?? throw new InvalidOperationException("The registry key could not be made: " + KeyPath);
            if (note == null)
            {
                key.DeleteValue(NameOf(account), throwOnMissingValue: false);
            }
            else
            {
                key.SetValue(NameOf(account), note, RegistryValueKind.String);
            }
        }

        private static string NameOf(string account)
        {
            return string.IsNullOrWhiteSpace(account) ? throw new ArgumentNullException(nameof(account)) : account.Trim();
        }
    }
}
