// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using OutlookAI.Core.Audit;

namespace OutlookAI.Core.Services
{
    /// <summary>The newest record of an earlier send of one draft.</summary>
    public sealed class SendHistoryEntry
    {
        /// <summary>Creates the entry.</summary>
        public SendHistoryEntry(string operation, DateTime timestampUtc)
        {
            Operation = operation ?? throw new ArgumentNullException(nameof(operation));
            TimestampUtc = timestampUtc;
        }

        /// <summary>
        /// <c>send</c> - the mail went out; <c>send_started</c> - it was handed to Outlook and no outcome
        /// was recorded after it; <c>send_outcome_unknown</c> - its answer never came back.
        /// </summary>
        public string Operation { get; }

        /// <summary>When that record was written, UTC.</summary>
        public DateTime TimestampUtc { get; }

        /// <summary>True when the record says the mail went out.</summary>
        public bool WasSent => string.Equals(Operation, SendHistory.Sent, StringComparison.Ordinal);
    }

    /// <summary>
    /// What earlier calls did with a draft, for the one moment <c>send</c> needs it: a draft that is gone
    /// or reads as sent, met by a call repeated after an answer that never came back. The record that
    /// settles it is the audit log, which every send step writes and which outlives the server process.
    /// <para>
    /// A seam of the mail service, and in the place its confirm-token store had, so the constructors keep
    /// their shape: null is the audit log.
    /// </para>
    /// </summary>
    public interface ISendHistory
    {
        /// <summary>The newest <c>send</c>, <c>send_started</c> or <c>send_outcome_unknown</c> record for this draft EntryID, or null.</summary>
        SendHistoryEntry? Latest(string draftEntryId);

        /// <summary>
        /// When <c>discard_draft</c> put this draft in Deleted Items, or null when there is no record that it did. False
        /// when the records could not be read, which says nothing either way.
        /// </summary>
        bool TryFindDiscard(string draftEntryId, out DateTime? discardedUtc);
    }

    /// <summary>
    /// The audit log as <see cref="ISendHistory"/>: the log this process writes.
    /// <para>
    /// Each send that passes the checks writes <c>send_started</c> and then one of <c>send</c>,
    /// <c>send_outcome_unknown</c> or a <c>send_refused</c> line marked <c>sendStarted="true"</c> - the COM
    /// layer stopped it before Outlook's Send. A <c>send</c> line anywhere settles it: the draft went out.
    /// Otherwise the newest start counts unless such a refusal cancels it; the answers to a repeated call
    /// (<c>already_sent</c>, <c>earlier_send_unconfirmed</c>) point back at a start and are passed over, and
    /// a refusal before any start (a code that did not fit, an item already sent) says nothing either way.
    /// </para>
    /// </summary>
    public sealed class SendHistory : ISendHistory
    {
        /// <summary>The audit operation of a mail that went out.</summary>
        public const string Sent = "send";

        /// <summary>The audit operation written before a send is handed to Outlook.</summary>
        public const string Started = "send_started";

        /// <summary>The audit operation of a send whose answer never came back.</summary>
        public const string OutcomeUnknown = "send_outcome_unknown";

        /// <summary>The audit operation of a send that was refused or stopped.</summary>
        public const string Refused = "send_refused";

        /// <summary>
        /// The field, and its value, that marks a <see cref="Refused"/> line written after <see cref="Started"/>:
        /// the COM layer stopped that send before Outlook was asked.
        /// </summary>
        public const string SendStartedField = "sendStarted";

        /// <summary>How many of a draft's newest send lines are read; a draft has a handful.</summary>
        private const int StepsRead = 32;

        private static readonly IReadOnlyList<string> Steps = new[] { Sent, Started, OutcomeUnknown, Refused };

        private static readonly IReadOnlyList<string> SentOnly = new[] { Sent };

        private static readonly IReadOnlyList<string> DiscardOnly = new[] { "discard_draft" };

        /// <inheritdoc />
        public SendHistoryEntry? Latest(string draftEntryId)
        {
            if (string.IsNullOrWhiteSpace(draftEntryId))
            {
                return null;
            }

            string id = draftEntryId.Trim();
            try
            {
                AuditLogScan scan = AuditLogReader.Read(AuditLog.EffectiveLogPath, new AuditLogFilter(null, null, Steps, id), StepsRead);
                SendHistoryEntry? sent = FirstSent(scan.Entries);
                if (sent == null && scan.Entries.Count >= StepsRead)
                {
                    // More lines than were read: the send line, if there is one, is older than all of them.
                    sent = FirstSent(AuditLogReader.Read(
                        AuditLog.EffectiveLogPath, new AuditLogFilter(null, null, SentOnly, id), 1).Entries);
                }

                return sent ?? NewestStart(scan.Entries);
            }
            catch (InvalidOperationException)
            {
                // How AuditLogReader says that it could not read the log. That says nothing about the draft; the
                // caller answers as it did before this look-up existed.
                return null;
            }
        }

        /// <inheritdoc />
        public bool TryFindDiscard(string draftEntryId, out DateTime? discardedUtc)
        {
            discardedUtc = null;
            try
            {
                IReadOnlyList<AuditLogEntry> newest = AuditLogReader.Read(
                    AuditLog.EffectiveLogPath, new AuditLogFilter(null, null, DiscardOnly, draftEntryId), 1).Entries;
                if (newest.Count > 0)
                {
                    discardedUtc = newest[0].TimestampUtc;
                }

                return true;
            }
            catch (InvalidOperationException)
            {
                return false;
            }
        }

        /// <summary>The newest <c>send</c> line among <paramref name="newestFirst"/>, or null.</summary>
        internal static SendHistoryEntry? FirstSent(IReadOnlyList<AuditLogEntry> newestFirst)
        {
            foreach (AuditLogEntry entry in newestFirst)
            {
                if (string.Equals(entry.Operation, Sent, StringComparison.Ordinal))
                {
                    return new SendHistoryEntry(Sent, entry.TimestampUtc);
                }
            }

            return null;
        }

        /// <summary>
        /// The newest send that reached Outlook, or may have, and has no recorded end: an unknown outcome, or a
        /// start that no refusal marked <see cref="SendStartedField"/> cancels.
        /// </summary>
        internal static SendHistoryEntry? NewestStart(IReadOnlyList<AuditLogEntry> newestFirst)
        {
            bool startCancelled = false;
            foreach (AuditLogEntry entry in newestFirst)
            {
                switch (entry.Operation)
                {
                    case OutcomeUnknown:
                        return new SendHistoryEntry(OutcomeUnknown, entry.TimestampUtc);

                    case Started when startCancelled:
                        startCancelled = false;
                        break;

                    case Started:
                        return new SendHistoryEntry(Started, entry.TimestampUtc);

                    case Refused when string.Equals(FieldOf(entry, SendStartedField), "true", StringComparison.Ordinal):
                        startCancelled = true;
                        break;
                }
            }

            return null;
        }

        private static string? FieldOf(AuditLogEntry entry, string key)
        {
            foreach (KeyValuePair<string, string> field in entry.Fields)
            {
                if (string.Equals(field.Key, key, StringComparison.Ordinal))
                {
                    return field.Value;
                }
            }

            return null;
        }
    }
}
