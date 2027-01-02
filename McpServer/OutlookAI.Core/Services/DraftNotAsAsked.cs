// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a draft tool answers when the draft it saved is not what was asked: reading it back out of the mailbox
    /// found another text, no signature, no quoted mail, another subject, other recipients, fewer attachments, or another
    /// importance or read receipt (<see cref="DraftReadBack"/>). It is an error, and a new draft is not opened, so that a draft reported as made
    /// is always one that is right. The answer and the log name the parts that differ, never what is in them. The answer
    /// also names the files Outlook refused to attach.
    /// </summary>
    public static class DraftNotAsAsked
    {
        /// <summary>The refusal code of <c>update_draft</c>, and the reason in the log for all five draft tools.</summary>
        public const string Reason = "draft_not_as_asked";

        /// <summary>
        /// The failure of a tool that makes a draft, already logged under <c>&lt;operation&gt;_refused</c>; null when
        /// <paramref name="comError"/> is another failure.
        /// </summary>
        internal static Exception? OfACreatedDraft(string operation, string? comError, string? entryId)
        {
            if (!ComErrorTokens.TryRead(comError, ComErrorTokens.DraftNotAsAsked, out string parts))
            {
                return null;
            }

            (string different, _, IReadOnlyList<string> refusedFiles) = DraftReadBack.NamesOf(parts);
            Log(operation, different, refusedFiles.Count, entryId);
            return new OperationOutcomeException(MutationOutcome.Applied, DescribeCreated(different, refusedFiles, entryId));
        }

        /// <summary>The same for <c>update_draft</c>, whose failures carry a reason code.</summary>
        internal static DraftRefusedException? OfAnUpdatedDraft(string? comError, string entryId)
        {
            if (!ComErrorTokens.TryRead(comError, ComErrorTokens.DraftNotAsAsked, out string parts))
            {
                return null;
            }

            (string different, bool onScreen, IReadOnlyList<string> refusedFiles) = DraftReadBack.NamesOf(parts);
            Log("update_draft", different, refusedFiles.Count, entryId);
            return new DraftRefusedException(Reason, DescribeUpdated(different, onScreen, refusedFiles));
        }

        /// <summary>What new_draft, reply_draft, replyall_draft and forward_draft say.</summary>
        internal static string DescribeCreated(string parts, IReadOnlyList<string> refusedFiles, string? entryId)
        {
            return "The draft was saved, but reading it back showed that it is NOT WHAT WAS ASKED. What differs: " + parts + "."
                + Refused(refusedFiles)
                + " It is in Drafts" + (entryId == null ? string.Empty : ", with entryId " + entryId)
                + ", and it was not opened for the user. Read it, then put it right with update_draft or remove it with "
                + "discard_draft. Making a new one without that leaves two." + NotAThirdTime;
        }

        /// <summary>
        /// What update_draft says. In a draft that is open on the screen, a text that differs can be what the person
        /// typed after the new text was written and before the save. Writing the same body again would throw that away,
        /// so the person is asked first. That it may have been typed is not in the log.
        /// </summary>
        internal static string DescribeUpdated(string parts, bool onScreen, IReadOnlyList<string> refusedFiles)
        {
            bool maybeTyped = onScreen && parts.Split(',').Any(part => part.Trim() == DraftPart.Text);
            return "The draft was changed and saved, but reading it back showed that it is NOT WHAT WAS ASKED. What differs: "
                + parts + (maybeTyped
                    ? ". The user has the draft open on the screen, so the text may differ by what they typed there during the "
                        + "change. Read it, and ask the user before you replace the text with body or body_html. Repeat update_draft "
                        + "without those for what else is missing or wrong; the lists of "
                    : ". Read it, then repeat update_draft with what is missing or wrong; the body and the lists of ")
                + "recipients are replaced whole, so giving those again doubles nothing. Attachments are not: the files this call "
                + "attached are on the draft already, so give only those it does not have." + Refused(refusedFiles) + NotAThirdTime;
        }

        private static string Refused(IReadOnlyList<string> files) =>
            files.Count == 0 ? string.Empty : " Outlook refused to attach: " + string.Join(", ", files) + ".";

        private const string NotAThirdTime = " Ask the user before trying a third time.";

        private static void Log(string operation, string parts, int refusedFiles, string? entryId)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation + "_refused", ("entryId", entryId), ("reason", Reason), ("differs", parts),
                    ("attachmentsFailed", refusedFiles == 0 ? null : refusedFiles.ToString(CultureInfo.InvariantCulture)));
            }
            catch (InvalidOperationException)
            {
                // outlook_health reports a log that cannot be written; the caller needs this message more.
            }
        }
    }
}
