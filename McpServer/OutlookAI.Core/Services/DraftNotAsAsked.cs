using System;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a draft tool answers when the draft it saved is not what was asked: reading it back out of the mailbox found
    /// another text, no signature, no quoted mail, another subject, other recipients or fewer attachments
    /// (<see cref="DraftReadBack"/>; question 223 (a), 2026-12-28). It is an error, and the draft is not opened: a draft
    /// reported as made is one that is right. The answer and the log name the parts, never what is in them.
    /// </summary>
    public static class DraftNotAsAsked
    {
        /// <summary>The refusal code of <c>update_draft</c>, and the reason in the log for all five draft tools.</summary>
        public const string Reason = "draft_not_as_asked";

        /// <summary>
        /// The failure of a tool that makes a draft, already logged under <c>&lt;operation&gt;_refused</c>, or null when
        /// <paramref name="comError"/> is another one.
        /// </summary>
        internal static Exception? OfACreatedDraft(string operation, string? comError, string? entryId)
        {
            if (!ComErrorTokens.TryRead(comError, ComErrorTokens.DraftNotAsAsked, out string parts))
            {
                return null;
            }

            Log(operation, parts, entryId);
            return new OperationOutcomeException(MutationOutcome.Applied, DescribeCreated(parts, entryId));
        }

        /// <summary>The same for <c>update_draft</c>, whose failures carry a reason code.</summary>
        internal static DraftRefusedException? OfAnUpdatedDraft(string? comError, string entryId)
        {
            if (!ComErrorTokens.TryRead(comError, ComErrorTokens.DraftNotAsAsked, out string parts))
            {
                return null;
            }

            Log("update_draft", parts, entryId);
            return new DraftRefusedException(Reason, DescribeUpdated(parts));
        }

        /// <summary>What new_draft, reply_draft, replyall_draft and forward_draft say. Pure, so T1 pins it.</summary>
        internal static string DescribeCreated(string parts, string? entryId)
        {
            return "The draft was saved, but reading it back showed that it is NOT WHAT WAS ASKED. What differs: " + parts
                + ". It is in Drafts" + (entryId == null ? string.Empty : ", with entryId " + entryId)
                + ", and it was not opened for the user. Read it, then put it right with update_draft or remove it with "
                + "discard_draft. Making a new one without that leaves two." + WhyClause;
        }

        /// <summary>What update_draft says. Pure, so T1 pins it.</summary>
        internal static string DescribeUpdated(string parts)
        {
            return "The draft was changed and saved, but reading it back showed that it is NOT WHAT WAS ASKED. What differs: "
                + parts + ". Read it, then repeat update_draft with what is missing or wrong; the body and the lists of "
                + "recipients are replaced whole, so giving those again doubles nothing." + WhyClause;
        }

        private const string WhyClause =
            " The usual cause is that somebody was typing in Outlook at that moment, so ask the user before trying a third time.";

        private static void Log(string operation, string parts, string? entryId)
        {
            try
            {
                Audit.AuditLog.Append(operation + "_refused", ("entryId", entryId), ("reason", Reason), ("differs", parts));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written; the caller needs this message more.
            }
        }
    }
}
