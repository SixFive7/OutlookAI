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
    /// Thrown when <c>send</c> refuses to send: a confirm code that does not fit, an item that is not a
    /// saved unsent draft, an identity that cannot be verified. Nothing was sent when this is thrown.
    /// <see cref="Reason"/> is a machine-readable code that is also written to the audit log.
    /// </summary>
    public sealed class SendRefusedException : Exception
    {
        /// <summary>Creates the refusal.</summary>
        public SendRefusedException(string reason, string message)
            : base(message)
        {
            Reason = reason;
        }

        /// <summary>Machine-readable refusal code (e.g. "draft_changed", "not_an_unsent_draft").</summary>
        public string Reason { get; }
    }

    /// <summary>
    /// The two things that let <c>send</c> send (Q257, decided by the maintainer 2026-12-21): the confirm
    /// code a preview gives, for a mail the user said yes to after seeing it, and the user's own words, for
    /// a mail the user told the AI up front to send without asking.
    /// <para>
    /// <b>The code is a fingerprint, not a ticket.</b> It is worked out from the draft's EntryID and the
    /// content hash (<see cref="Com.SendContentHash"/>), so it needs no list, no clock and nothing to use
    /// up: it fits for as long as the draft is what the user was shown - an hour later, after a server
    /// restart - and it cannot send a mail twice, because a draft that has gone out reads as sent or is
    /// gone. Until Q257 it was a random token held in memory for 120 s, used up by any attempt, and an
    /// agent working on its own waited for a confirmation it had already been given, while a user who took
    /// longer than two minutes to answer found it expired.
    /// </para>
    /// <para>
    /// It is no secret, and need not be one: whoever can call <c>send</c> can pass the user's words
    /// instead, and what stands between a model and a mail the user did not want is the steering in the
    /// tool's text, not this code. The code ties a yes to the content it was given for. Its first part is
    /// the draft's own, so a code of another draft is told apart from a draft that changed.
    /// </para>
    /// </summary>
    public static class SendApproval
    {
        /// <summary>What every confirm code starts with.</summary>
        public const string CodePrefix = "confirm-";

        /// <summary>
        /// How much of the user's words the audit log keeps. A direction to send is a sentence; a longer
        /// value is a quote of something else, and the log keeps its start.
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
        /// The user's words as the audit log keeps them: null when blank - a blank value is no direction -
        /// and otherwise on one line, every run of white space one space, other control characters left
        /// out, and at most <see cref="UserDirectionMaxChars"/> characters, a cut one ending in "...".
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

            if (line.Length > UserDirectionMaxChars)
            {
                int keep = UserDirectionMaxChars - 3;
                if (char.IsHighSurrogate(line[keep - 1]))
                {
                    keep--;
                }

                line.Length = keep;
                line.Append("...");
            }

            return line.ToString();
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
