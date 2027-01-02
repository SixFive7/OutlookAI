// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookAI.Core.Audit;

namespace OutlookAI.Core.Services
{
    /// <summary>The newest record of an earlier send of one draft.</summary>
    public sealed class SendHistoryEntry
    {
        /// <summary>Creates the entry.</summary>
        public SendHistoryEntry(
            string operation, DateTime timestampUtc, string? store = null, string? account = null, DateTime? deliverAfterUtc = null)
        {
            Operation = operation ?? throw new ArgumentNullException(nameof(operation));
            TimestampUtc = timestampUtc;
            Store = store;
            Account = account;
            DeliverAfterUtc = deliverAfterUtc;
        }

        /// <summary>
        /// <c>send</c> - the mail went out; <c>send_started</c> - it was handed to Outlook and no outcome
        /// was recorded after it; <c>send_outcome_unknown</c> - its answer never came back.
        /// </summary>
        public string Operation { get; }

        /// <summary>When that record was written, UTC.</summary>
        public DateTime TimestampUtc { get; }

        /// <summary>The mailbox the draft was in, as that record has it.</summary>
        public string? Store { get; }

        /// <summary>The address it goes out from, as that record has it.</summary>
        public string? Account { get; }

        /// <summary>The delivery time the mail had when it was sent, UTC; null for none.</summary>
        public DateTime? DeliverAfterUtc { get; }

        /// <summary>True when the record says the mail went out.</summary>
        public bool WasSent => string.Equals(Operation, SendHistory.Sent, StringComparison.Ordinal);
    }

    /// <summary>
    /// What earlier calls did with a draft. <c>send</c> asks it when a draft is gone or reads as sent, as it does when
    /// a call is repeated after an answer that never came back. The audit log settles that: every step of a send is
    /// written there, and it outlives the server process.
    /// </summary>
    public interface ISendHistory
    {
        /// <summary>
        /// What is recorded of the sends of this draft EntryID: that it went out, or else the newest attempt of which the outcome is
        /// not known. Null when there is neither.
        /// </summary>
        SendHistoryEntry? Latest(string draftEntryId);

        /// <summary>
        /// When <c>discard_draft</c> put this draft in Deleted Items, or null when there is no record that it did. False
        /// when the records could not be read, which says nothing either way.
        /// </summary>
        bool TryFindDiscard(string draftEntryId, out DateTime? discardedUtc);
    }

    /// <summary>
    /// <see cref="ISendHistory"/> by the audit log this process writes.
    /// <para>
    /// A send that passes the checks writes <c>send_started</c>, and then <c>send</c>, <c>send_outcome_unknown</c>, or
    /// a <c>send_refused</c> line marked <c>sendStarted="true"</c> when the COM layer stopped it before Outlook's Send.
    /// A <c>send</c> line settles it: the draft went out. Otherwise the newest start counts, unless such a refusal
    /// cancels it. Every other refusal says nothing either way: one from before any start, or the answer to a repeated
    /// call (<c>already_sent</c>, <c>earlier_send_unconfirmed</c>).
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
        /// The field that marks, with the value <c>true</c>, a <see cref="Refused"/> line written after
        /// <see cref="Started"/>: the COM layer stopped that send before Outlook was asked.
        /// </summary>
        public const string SendStartedField = "sendStarted";

        /// <summary>The field of a <see cref="Sent"/> line with the delivery time of the mail, where it has one.</summary>
        public const string DeliverAfterField = "deliverAfterUtc";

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
                // How AuditLogReader says that it could not read the log, which says nothing about the draft.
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
                    return EntryOf(entry);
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
                        return EntryOf(entry);

                    case Started when startCancelled:
                        startCancelled = false;
                        break;

                    case Started:
                        return EntryOf(entry);

                    case Refused when string.Equals(FieldOf(entry, SendStartedField), "true", StringComparison.Ordinal):
                        startCancelled = true;
                        break;
                }
            }

            return null;
        }

        private static SendHistoryEntry EntryOf(AuditLogEntry entry) =>
            new SendHistoryEntry(
                entry.Operation,
                entry.TimestampUtc,
                FieldOf(entry, "store"),
                FieldOf(entry, "account"),
                DateTime.TryParse(
                    FieldOf(entry, DeliverAfterField), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime at) ? at : (DateTime?)null);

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
