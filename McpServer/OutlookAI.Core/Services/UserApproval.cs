using System;
using System.Globalization;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>Whether a confirm code fits what it is given back for (<see cref="UserApproval"/>).</summary>
    public enum ApprovalCodeFit
    {
        /// <summary>The code was given for this, as it is now: it may go ahead.</summary>
        Fits = 0,

        /// <summary>The code was given for this, but it has changed since.</summary>
        Changed = 1,

        /// <summary>The code was not given for this: another one's, mistyped, or not a code at all.</summary>
        NotForThis = 2,
    }

    /// <summary>
    /// The two things that let a call do what needs the user's yes - <c>send</c> (Q257, decided by the
    /// maintainer 2026-12-21) and, in the same way, <c>fix_search</c> (question 260): the confirm code a
    /// preview gives, for what the user said yes to after seeing it, and the user's own words, for what the
    /// user told the AI up front to do without asking.
    /// <para>
    /// <b>The code is a fingerprint, not a ticket.</b> It is worked out from what the call is about and the
    /// state that was in - for a mail the draft's EntryID and the content hash
    /// (<see cref="Com.SendContentHash"/>) - so it needs no list and no clock: it fits for as long as that is
    /// what the user was shown - an hour later, after a server restart. It cannot send a mail twice, because a
    /// draft that has gone out reads as sent or is gone. A repair has no such end of its own, so its state
    /// names the occasion: the mails, the standstill or the setting it is about, and how often this server
    /// has done it before. Until Q257 it was a random token held in memory for 120 s,
    /// used up by any attempt, and an agent working on its own waited for a confirmation it had already been
    /// given, while a user who took longer than two minutes to answer found it expired.
    /// </para>
    /// <para>
    /// It is no secret, and need not be one: whoever can call the tool can pass the user's words instead, and
    /// what stands between a model and what the user did not want is the steering in the tool's text, not
    /// this code. The code ties a yes to what it was given for. Its first part is that thing's own, so a code
    /// of another one is told apart from one that changed.
    /// </para>
    /// </summary>
    public static class UserApproval
    {
        /// <summary>What every confirm code starts with.</summary>
        public const string CodePrefix = "confirm-";

        /// <summary>
        /// How much of the user's words the audit log keeps. A direction is a sentence; a longer value is a
        /// quote of something else, and the log keeps its start.
        /// </summary>
        public const int UserDirectionMaxChars = 500;

        /// <summary>What <see cref="Decide"/> came to.</summary>
        public sealed class Answer
        {
            internal Answer(string? by, ApprovalCodeFit? codeMisfit)
            {
                By = by;
                CodeMisfit = codeMisfit;
            }

            /// <summary>
            /// What approved it, as the audit log writes it: <c>confirm_token</c>, <c>user_direction</c> or both
            /// with a plus sign between them. Null when nothing did: the call is refused.
            /// </summary>
            public string? By { get; }

            /// <summary>Why the code does not fit; null when it fits or none was given.</summary>
            public ApprovalCodeFit? CodeMisfit { get; }
        }

        private const int ThingPartLength = 8;
        private const int StatePartLength = 16;

        /// <summary>
        /// The confirm code for <paramref name="thing"/> as it is now: for <c>send</c> the draft's EntryID and
        /// its content hash, for <c>fix_search</c> the repair with what it is about and the occasion its
        /// preview was made on.
        /// </summary>
        public static string CodeFor(string thing, string state)
        {
            if (string.IsNullOrWhiteSpace(thing))
            {
                throw new ArgumentException("What the code is for must not be blank.", nameof(thing));
            }

            if (string.IsNullOrWhiteSpace(state))
            {
                throw new ArgumentException("The state the code is for must not be blank.", nameof(state));
            }

            return CodePrefix + ThingPart(thing) + "-" + StatePart(thing, state);
        }

        /// <summary>Whether <paramref name="code"/> was given for <paramref name="thing"/> as it is now.</summary>
        public static ApprovalCodeFit Check(string? code, string thing, string state)
        {
            string given = (code ?? string.Empty).Trim();
            string expected = CodeFor(thing, state);
            if (string.Equals(given, expected, StringComparison.OrdinalIgnoreCase))
            {
                return ApprovalCodeFit.Fits;
            }

            string thingPrefix = CodePrefix + ThingPart(thing) + "-";
            return given.StartsWith(thingPrefix, StringComparison.OrdinalIgnoreCase)
                ? ApprovalCodeFit.Changed
                : ApprovalCodeFit.NotForThis;
        }

        /// <summary>
        /// Whether a call with this code, these words (<see cref="NormaliseUserDirection"/>) or both may go
        /// ahead. A code that does not fit refuses it only when it comes alone: once the user's words are
        /// given, they decide, and the code is set aside. A call with neither asks for a preview and never
        /// comes here.
        /// </summary>
        public static Answer Decide(string? code, string? direction, string thing, string state)
        {
            ApprovalCodeFit? fit = code == null ? (ApprovalCodeFit?)null : Check(code, thing, state);
            bool codeFits = fit == ApprovalCodeFit.Fits;
            string? by = codeFits && direction != null ? "confirm_token+user_direction"
                : codeFits ? "confirm_token"
                : direction != null ? "user_direction"
                : null;
            return new Answer(by, codeFits ? null : fit);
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

        private static string ThingPart(string thing)
        {
            // "draft" and "content" are part of the recipe since the codes were send's alone: another word would
            // change every code a preview has given.
            return Fingerprint("draft|" + thing.Trim().ToUpperInvariant()).Substring(0, ThingPartLength);
        }

        private static string StatePart(string thing, string state)
        {
            return Fingerprint("content|" + thing.Trim().ToUpperInvariant() + "|" + state.Trim())
                .Substring(0, StatePartLength);
        }

        private static string Fingerprint(string value)
        {
            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(value));
        }
    }
}
