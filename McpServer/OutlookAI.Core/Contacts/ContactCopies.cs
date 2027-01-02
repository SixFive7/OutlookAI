// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using OutlookAI.Core.Audit;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The runs of changes to contacts on the disk: a folder for each inside <see cref="ContactCopyFolder.Root"/>, with its journal
    /// (<see cref="ContactJournal"/>) and, written by the Outlook side, the copies of the contacts it touched. They hold what
    /// stands in people's address books, so they go after <see cref="KeptDays"/> days: when the mail server starts, which also
    /// reaches those of somebody who changes no more contacts, and when a run starts.
    /// </summary>
    internal sealed class ContactCopies
    {
        /// <summary>How many days a run can be undone.</summary>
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

        /// <summary>
        /// Adds a line to a run's journal. It is on the disk, not in the cache, when this returns. After a line that was cut off it
        /// starts on a line of its own: on that one, both would be lost.
        /// </summary>
        public void Append(string run, string line)
        {
            using (FileStream journal = new FileStream(
                Path.Combine(ContactCopyFolder.OfRun(run), JournalName), FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read))
            {
                byte[] bytes = new UTF8Encoding(false).GetBytes((AuditLogFile.EndsMidLine(journal.SafeFileHandle) ? "\n" : string.Empty) + line + "\n");
                journal.Seek(0, SeekOrigin.End);
                journal.Write(bytes, 0, bytes.Length);
                journal.Flush(flushToDisk: true);
            }
        }

        /// <summary>
        /// One run, or null when it is not kept. One that is past its last day is not either, also while a program holds its files
        /// and they could not be removed yet.
        /// </summary>
        public ContactRun? Read(string? run)
        {
            if (!(StartOf(run) is DateTime started) || IsPast(started))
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

        /// <summary>
        /// The kept runs, newest first, and how many could not be read: another program can hold a journal, and that is no reason to
        /// give none of the others.
        /// </summary>
        public (IReadOnlyList<ContactRun> Runs, int NotRead) ReadAll()
        {
            List<ContactRun> runs = new List<ContactRun>();
            int notRead = 0;
            foreach (string name in Names().OrderByDescending(run => run, StringComparer.Ordinal))
            {
                try
                {
                    if (Read(name) is ContactRun run)
                    {
                        runs.Add(run);
                    }
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    notRead++;
                }
            }

            return (runs, notRead);
        }

        /// <summary>
        /// Removes the runs that are past their time. One that does not go, because a program has a file of it open, goes a
        /// next time: this never fails.
        /// </summary>
        public void RemoveOld()
        {
            foreach (string run in Names().Where(run => IsPast(StartOf(run)!.Value)))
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

        /// <summary>Whether the last day of a run that started then is over.</summary>
        private bool IsPast(DateTime startedUtc)
        {
            return string.CompareOrdinal(KeptUntil(startedUtc), _utcNow().ToString(DayFormat, CultureInfo.InvariantCulture)) < 0;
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
