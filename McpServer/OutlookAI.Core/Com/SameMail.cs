// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Com
{
    /// <summary>What both the search index and the list of a folder in Outlook say of a mail.</summary>
    public sealed class ComMailMarks
    {
        /// <summary>Creates the marks of one mail.</summary>
        public ComMailMarks(
            string? subject, DateTime? timeUtc, long? sizeBytes, IReadOnlyList<string>? senderNames, IReadOnlyList<string>? senderAddresses)
        {
            Subject = subject;
            TimeUtc = timeUtc;
            SizeBytes = sizeBytes;
            SenderNames = senderNames ?? Array.Empty<string>();
            SenderAddresses = senderAddresses ?? Array.Empty<string>();
        }

        /// <summary>Its subject.</summary>
        public string? Subject { get; }

        /// <summary>
        /// When it came in, in UTC. For an item that never did, such as an appointment, when it was made: that is what the index files as
        /// its date.
        /// </summary>
        public DateTime? TimeUtc { get; }

        /// <summary>Its size.</summary>
        public long? SizeBytes { get; }

        /// <summary>The names of who it is from and of who sent it.</summary>
        public IReadOnlyList<string> SenderNames { get; }

        /// <summary>Their addresses.</summary>
        public IReadOnlyList<string> SenderAddresses { get; }
    }

    /// <summary>A mail in Outlook that can be the one a search hit stands for.</summary>
    public sealed class ComMailCandidate
    {
        /// <summary>Creates a candidate.</summary>
        public ComMailCandidate(string entryId, string? storeId, ComMailMarks marks)
        {
            EntryId = entryId;
            StoreId = storeId;
            Marks = marks;
        }

        /// <summary>Its entry id, which opens it.</summary>
        public string EntryId { get; }

        /// <summary>The store of the folder it stands in; null when Outlook did not say.</summary>
        public string? StoreId { get; }

        /// <summary>What its folder's list says of it.</summary>
        public ComMailMarks Marks { get; }
    }

    /// <summary>
    /// Which mail of Outlook's a search hit stands for, where the hit's id is not one that Outlook takes. A mail that only looks like it is
    /// not taken for it: with an hourly report, the mail beside the one that was moved away has the same subject and the same sender. Pure.
    /// </summary>
    public static class SameMail
    {
        /// <summary>The marks the index gives of a hit's mail.</summary>
        public static ComMailMarks MarksOf(IndexHit hit)
        {
            if (hit == null)
            {
                throw new ArgumentNullException(nameof(hit));
            }

            return new ComMailMarks(HitLocator.SubjectOf(hit), hit.DateReceivedUtc, hit.SizeBytes, Given(hit.FromName), Given(hit.FromAddress));
        }

        /// <summary>
        /// Whether a mail can be the one asked for: it has its subject and its time, as far as the index gave one. Outlook's time reaches .NET rounded
        /// to the thousandth of a second, and Exchange stores finer parts (224 of 253 mails, measured 2026-12-29). So 59.9996 s comes as the next whole
        /// second, and a whole second can be of the second before it.
        /// </summary>
        public static bool CanBe(ComMailMarks asked, ComMailMarks there)
        {
            return MissingMails.SameSubject(there.Subject, asked.Subject)
                && (asked.TimeUtc == null || AtOneTime(asked.TimeUtc, there.TimeUtc) || AtOneTime(asked.TimeUtc, there.TimeUtc?.AddMilliseconds(-1)));
        }

        /// <summary>
        /// The one mail the hit stands for: of those that <see cref="CanBe"/> it, the only one with its size and its sender as well. Null when there
        /// is none, or more than one.
        /// </summary>
        public static ComMailCandidate? Of(ComMailMarks asked, IEnumerable<ComMailCandidate> candidates)
        {
            List<ComMailCandidate> alike = candidates
                .Where(c => CanBe(asked, c.Marks) && !Differ(asked.SizeBytes, c.Marks.SizeBytes) && !SendersDiffer(asked, c.Marks))
                .GroupBy(c => c.EntryId, StringComparer.OrdinalIgnoreCase)
                .Select(same => same.First())
                .ToList();
            return alike.Count == 1 ? alike[0] : null;
        }

        /// <summary>
        /// Whether two times in UTC are one mail's: of the same second. The index cuts its times off there, and Outlook gives thousandths too (measured
        /// on Exchange, 2026-12-29).
        /// </summary>
        public static bool AtOneTime(DateTime? oneUtc, DateTime? otherUtc)
        {
            return oneUtc.HasValue && otherUtc.HasValue && oneUtc.Value.Ticks / TimeSpan.TicksPerSecond == otherUtc.Value.Ticks / TimeSpan.TicksPerSecond;
        }

        private static bool Differ(long? one, long? other) => one.HasValue && other.HasValue && one != other;

        /// <summary>By their addresses where both sides give one: two people can have one name, and a report's sender often has the name of a machine.</summary>
        private static bool SendersDiffer(ComMailMarks one, ComMailMarks other)
        {
            static bool NoneShared(IEnumerable<string> some, IReadOnlyList<string> others) => !some.Any(s => others.Contains(s, StringComparer.OrdinalIgnoreCase));
            List<string> addresses = one.SenderAddresses.Where(MailRecipients.IsSmtpAddress).ToList();
            List<string> others = other.SenderAddresses.Where(MailRecipients.IsSmtpAddress).ToList();
            return addresses.Count > 0 && others.Count > 0
                ? NoneShared(addresses, others)
                : one.SenderNames.Count > 0 && other.SenderNames.Count > 0 && NoneShared(one.SenderNames, other.SenderNames);
        }

        private static IReadOnlyList<string> Given(string? text) => string.IsNullOrEmpty(text) ? Array.Empty<string>() : new[] { text! };
    }
}
