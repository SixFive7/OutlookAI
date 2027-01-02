// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>Whether a confirm code given to <c>send</c> fits the draft it is sent with.</summary>
    public enum SendCodeFit
    {
        /// <summary>The code was given for this draft, as it is now: the send may go ahead.</summary>
        Fits = 0,

        /// <summary>The code was given for this draft, but the draft has changed since.</summary>
        DraftChanged = 1,

        /// <summary>The code was not given for this draft: another draft's, mistyped, or not a code at all.</summary>
        NotForThisDraft = 2,
    }

    /// <summary>
    /// Thrown when <c>send</c> refuses to send: the confirm code does not fit, the item is no saved unsent draft, or
    /// its sender cannot be verified. Nothing was sent then. The audit log gets <see cref="Reason"/> too.
    /// </summary>
    public sealed class SendRefusedException : Exception, IKnownFailure
    {
        /// <summary>Creates the refusal.</summary>
        public SendRefusedException(string reason, string message)
            : base(message)
        {
            Reason = reason;
        }

        /// <summary>The refusal as a code, such as "draft_changed" or "not_an_unsent_draft".</summary>
        public string Reason { get; }

        /// <summary>
        /// Certain: everything that refuses a send comes before the mail is given to Outlook to send, which is the code, the hash of
        /// the content and the sender that is read back.
        /// </summary>
        public FailureAnswer Answer => new FailureAnswer(
            "SendRefused", "Nothing was sent. The message says why and what to do next.", reason: Reason);
    }

    /// <summary>
    /// The two things that let <c>send</c> send: the confirm code a preview gives, for a mail the user said yes to
    /// after seeing it, and the user's own words, for a mail the user told the AI up front to send without asking.
    /// <para>
    /// The code is worked out from the draft's EntryID and the hash of its content (<see cref="Com.SendContentHash"/>),
    /// so nothing is kept, and it fits for as long as the draft is what the user was shown, also after a restart of the
    /// server. It cannot send a mail twice, because a draft that went out reads as sent or is gone.
    /// </para>
    /// <para>
    /// It is no secret: whoever can call <c>send</c> can pass the user's words as well. It ties a yes to the content it
    /// was given for. Its first part is the draft's own, so that the code of another draft is told apart from a draft
    /// that changed.
    /// </para>
    /// </summary>
    public static class SendApproval
    {
        /// <summary>What every confirm code starts with.</summary>
        public const string CodePrefix = "confirm-";

        /// <summary>
        /// How much of the user's words the audit log keeps. A direction to send is a sentence; of something longer, as
        /// a quote of another text is, the log keeps the start.
        /// </summary>
        public const int UserDirectionMaxChars = 500;

        private const int DraftPartLength = 8;
        private const int ContentPartLength = 16;

        /// <summary>The confirm code for this draft with this content.</summary>
        public static string CodeFor(string draftEntryId, string contentHash)
        {
            if (string.IsNullOrWhiteSpace(draftEntryId))
            {
                throw new ArgumentException("Draft EntryID must not be blank.", nameof(draftEntryId));
            }

            if (string.IsNullOrWhiteSpace(contentHash))
            {
                throw new ArgumentException("Content hash must not be blank.", nameof(contentHash));
            }

            return CodePrefix + DraftPart(draftEntryId) + "-" + ContentPart(draftEntryId, contentHash);
        }

        /// <summary>Whether <paramref name="code"/> fits this draft with this content.</summary>
        public static SendCodeFit Check(string? code, string draftEntryId, string contentHash)
        {
            string given = (code ?? string.Empty).Trim();
            string expected = CodeFor(draftEntryId, contentHash);
            if (string.Equals(given, expected, StringComparison.OrdinalIgnoreCase))
            {
                return SendCodeFit.Fits;
            }

            string draftPrefix = CodePrefix + DraftPart(draftEntryId) + "-";
            return given.StartsWith(draftPrefix, StringComparison.OrdinalIgnoreCase)
                ? SendCodeFit.DraftChanged
                : SendCodeFit.NotForThisDraft;
        }

        /// <summary>
        /// The user's words as the audit log keeps them: on one line, every run of white space one space, other control
        /// characters left out, and at most <see cref="UserDirectionMaxChars"/> characters, with "..." at the end of a
        /// cut one. Null when blank, because that is no direction.
        /// </summary>
        public static string? NormaliseUserDirection(string? words)
        {
            if (string.IsNullOrWhiteSpace(words))
            {
                return null;
            }

            StringBuilder line = new StringBuilder(words!.Length);
            bool pendingSpace = false;
            foreach (char c in words)
            {
                if (char.IsWhiteSpace(c))
                {
                    pendingSpace = line.Length > 0;
                    continue;
                }

                if (char.IsControl(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.Format)
                {
                    continue;
                }

                if (pendingSpace)
                {
                    line.Append(' ');
                    pendingSpace = false;
                }

                line.Append(c);
            }

            if (line.Length == 0)
            {
                return null;
            }

            string said = line.ToString();
            return said.Length <= UserDirectionMaxChars ? said : TextCut.Start(said, UserDirectionMaxChars - 3) + "...";
        }

        private static string DraftPart(string draftEntryId)
        {
            return Fingerprint("draft|" + draftEntryId.Trim().ToUpperInvariant()).Substring(0, DraftPartLength);
        }

        private static string ContentPart(string draftEntryId, string contentHash)
        {
            return Fingerprint("content|" + draftEntryId.Trim().ToUpperInvariant() + "|" + contentHash.Trim())
                .Substring(0, ContentPartLength);
        }

        private static string Fingerprint(string value)
        {
            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(value));
        }
    }
}
