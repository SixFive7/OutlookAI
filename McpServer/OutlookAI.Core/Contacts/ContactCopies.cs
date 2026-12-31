// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The runs of changes to contacts on the disk: a folder for each inside <see cref="ContactCopyFolder.Root"/>, with its journal
    /// (<see cref="ContactJournal"/>) and, written by the Outlook side, the copies of the contacts it touched. They hold what
    /// stands in people's address books, so they go after <see cref="KeptDays"/> days: when the mail server starts and when a
    /// run starts, so that it also ends when nobody changes a contact any more.
    /// </summary>
    internal sealed class ContactCopies
    {
        /// <summary>How long a run can be undone, by the owner's choice of 2026-12-28 (question 271).</summary>
        public const int KeptDays = 90;

        private const string JournalName = "journal.jsonl";
        private const string TimeFormat = "yyyyMMdd'T'HHmmss'Z'";
        private const string DayFormat = "yyyy-MM-dd";

        private readonly Func<DateTime> _utcNow;

        /// <summary>The runs of this user, by the clock of the PC or, in a test, by its own.</summary>
        public ContactCopies(Func<DateTime>? utcNow = null)
        {
            _utcNow = utcNow ?? (() => DateTime.UtcNow);
        }

        /// <summary>
        /// When a run of this name started, UTC; null when no run is called so. Whatever else stands in the folder is not read and
        /// not removed.
        /// </summary>
        public static DateTime? StartOf(string? run)
        {
            int dash = run?.IndexOf('-') ?? -1;
            return ContactCopyFolder.IsPlainName(run) && dash == run!.Length - 5
                && DateTime.TryParseExact(
                    run.Substring(0, dash), TimeFormat, CultureInfo.InvariantCulture,
                    DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTime started)
                ? started
                : (DateTime?)null;
        }

        /// <summary>The last day a run can be undone, to its end, UTC.</summary>
        public static string KeptUntil(DateTime startedUtc)
        {
            return startedUtc.AddDays(KeptDays).ToString(DayFormat, CultureInfo.InvariantCulture);
        }

        /// <summary>Makes the folder of a new run, with the first line of its journal, and gives the run's name.</summary>
        public string Start(string? undoes)
        {
            string run;
            do
            {
                run = _utcNow().ToString(TimeFormat, CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N").Substring(0, 4);
            }
            while (Directory.Exists(ContactCopyFolder.OfRun(run)));

            Directory.CreateDirectory(ContactCopyFolder.OfRun(run));
            Append(run, ContactJournal.RunLine(run, undoes));
            return run;
        }

        /// <summary>Adds a line to a run's journal. It is on the disk, not in the cache, when this returns.</summary>
        public void Append(string run, string line)
        {
            byte[] bytes = new UTF8Encoding(false).GetBytes(line + "\n");
            using (FileStream journal = new FileStream(
                Path.Combine(ContactCopyFolder.OfRun(run), JournalName), FileMode.Append, FileAccess.Write, FileShare.Read))
            {
                journal.Write(bytes, 0, bytes.Length);
                journal.Flush(flushToDisk: true);
            }
        }

        /// <summary>One run, or null when it is not kept.</summary>
        public ContactRun? Read(string? run)
        {
            if (!(StartOf(run) is DateTime started))
            {
                return null;
            }

            try
            {
                using (FileStream journal = new FileStream(
                    Path.Combine(ContactCopyFolder.OfRun(run!), JournalName), FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (StreamReader reader = new StreamReader(journal, Encoding.UTF8))
                {
                    return ContactJournal.Read(run!, started, reader.ReadToEnd().Split('\n').Where(line => line.Length > 0));
                }
            }
            catch (Exception ex) when (ex is FileNotFoundException || ex is DirectoryNotFoundException)
            {
                return null;
            }
        }

        /// <summary>The kept runs, newest first.</summary>
        public IReadOnlyList<ContactRun> ReadAll()
        {
            return Names().OrderByDescending(run => run, StringComparer.Ordinal).Select(Read).OfType<ContactRun>().ToList();
        }

        /// <summary>
        /// Removes the runs that are past their time. One that does not go, because a program has a file of it open, goes a
        /// next time: this never fails.
        /// </summary>
        public void RemoveOld()
        {
            string today = _utcNow().ToString(DayFormat, CultureInfo.InvariantCulture);
            foreach (string run in Names().Where(run => string.CompareOrdinal(KeptUntil(StartOf(run)!.Value), today) < 0))
            {
                try
                {
                    Directory.Delete(ContactCopyFolder.OfRun(run), recursive: true);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                }
            }
        }

        private static IReadOnlyList<string> Names()
        {
            try
            {
                return Directory.GetDirectories(ContactCopyFolder.Root).Select(Path.GetFileName).Where(run => StartOf(run) != null).ToList()!;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                // No folder yet: nothing was ever changed.
                return Array.Empty<string>();
            }
        }
    }
}
