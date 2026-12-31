// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Who gave a mail the title it has.</summary>
    public enum DraftTitleBy
    {
        /// <summary>It is the one the mail had as its window opened: Outlook's own on a reply or a forward.</summary>
        Opened,

        /// <summary>Claude wrote it, for this pane.</summary>
        Claude,

        /// <summary>The person typed it, over whatever was there.</summary>
        Person,
    }

    /// <summary>
    /// The title of a mail as one request is given it: the one Outlook set, the one that is there now, and whose that is.
    /// Pure.
    /// <para>
    /// Decided by the maintainer 2026-12-28 (question 285, his own wish of GitHub issue 1): both "Draft new email" and
    /// "Edit current draft" give Claude the title as Outlook set it, because the title of a reply or a forward stays as it
    /// is. A new draft is not given the title Claude wrote for the old one, no more than the old draft itself; an edit is
    /// given what stands there now. A title the person typed is no old draft but what they want, so both get it.
    /// </para>
    /// </summary>
    public sealed class DraftTitle
    {
        /// <summary>The longest title an answer can give: what Outlook's own title box takes.</summary>
        public const int LongestTitle = 255;

        /// <summary>Nothing, or nothing but the marks of a reply or a forward, in whatever language: RE:, FW:, AW: WG:.</summary>
        private static readonly Regex SaysNothing = new Regex(
            @"^\s*(?:\p{L}{1,10}(?:\[\d+\])?\s?[:\uFF1A]\s*)*$", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        internal DraftTitle(string opened, string now, DraftTitleBy by)
        {
            Opened = opened;
            Now = now;
            By = by;
        }

        /// <summary>The title as the mail's window opened; empty for none.</summary>
        public string Opened { get; }

        /// <summary>The title as this request is given it; empty for none.</summary>
        public string Now { get; }

        /// <summary>Whose <see cref="Now"/> is.</summary>
        public DraftTitleBy By { get; }

        /// <summary>
        /// This title for a request that starts over: Claude's own from before goes with the old draft, and the mail has the
        /// one it opened with again.
        /// </summary>
        internal DraftTitle StartingOver()
        {
            return By == DraftTitleBy.Claude ? new DraftTitle(Opened, Opened, DraftTitleBy.Opened) : this;
        }

        /// <summary>
        /// What the mail's title becomes with an answer, or null when it stays: the one the answer names, else the one
        /// Claude was given - which after a new draft is not the one that is there, when that was Claude's.
        /// </summary>
        /// <param name="named">The title the answer names; null for none.</param>
        /// <param name="there">The title in the mail.</param>
        public string? After(string? named, string? there)
        {
            string next = named ?? Now;
            return Same(next, there) ? null : next;
        }

        /// <summary>Whether two titles read the same; spaces around them are none of either.</summary>
        internal static bool Same(string? one, string? other)
        {
            return string.Equals((one ?? "").Trim(), (other ?? "").Trim(), StringComparison.Ordinal);
        }

        /// <summary>
        /// What a request says about the title, as a section of its prompt. The titles are content like the draft, and
        /// fenced like it: a reply's comes from somebody else's mail.
        /// </summary>
        public void Append(StringBuilder prompt)
        {
            prompt.AppendLine("## Title");
            prompt.AppendLine();
            if (Opened.Trim().Length > 0)
            {
                prompt.AppendLine("The title (subject) of the email as it was when the user opened it:");
                PromptFence.Append(prompt, Opened);
            }

            bool another = By != DraftTitleBy.Opened;
            if (Now.Trim().Length == 0)
                prompt.AppendLine(another ? "The user took it out, and the email has no title now." : "The email has no title (subject) yet.");
            else if (another)
            {
                prompt.AppendLine(By == DraftTitleBy.Claude ? "The title it has now, which you wrote earlier:" : "The title it has now, which the user typed:");
                PromptFence.Append(prompt, Now);
            }

            prompt.AppendLine(Rule);
            prompt.AppendLine("To give the email a title or another one, write it as plain text on a line of its own in front of your text, like this: "
                + "[[title: Minutes of Monday's meeting]]. That line is not part of the text. Without it the title stays as it is.");
        }

        private string Rule
        {
            get
            {
                if (SaysNothing.IsMatch(Now))
                {
                    return "Write one: short, saying what the email is about, in the language of the email"
                        + (Now.Trim().Length == 0 ? "." : ", behind the mark of a reply or a forward that is there.");
                }

                switch (By)
                {
                    case DraftTitleBy.Claude:
                        return "Leave it when it still says what the email is about, and give the email another one when it does not or when the request asks for one.";
                    case DraftTitleBy.Person:
                        return "The user chose it, so it stays exactly as it is, unless the request asks for another one.";
                    default:
                        return "Keep it exactly as it is, the mark of a reply or a forward included, unless the request asks for another one.";
                }
            }
        }

        /// <summary>The pane's word for a title that an answer changed.</summary>
        /// <param name="was">The one that was there; it stands here in full, because nothing brings it back.</param>
        /// <param name="next">The one that is there now.</param>
        public string Told(string? was, string next)
        {
            string old = (was ?? "").Trim();
            string it = Same(next, Opened) && Opened.Trim().Length > 0
                ? "The title is the one the mail opened with again"
                : next.Trim().Length == 0 ? "The title of the old draft is gone" : old.Length == 0 ? "The AI wrote the title" : "The AI changed the title";
            return old.Length == 0 ? it + "." : it + "; it was \"" + old + "\".";
        }
    }

    /// <summary>
    /// What the pane remembers of one mail's title, to tell whose it is: the one the mail opened with, and those Claude wrote
    /// since. Any other was typed by the person.
    /// </summary>
    public sealed class DraftTitleMemory
    {
        private readonly string _opened;
        private readonly HashSet<string> _claudes = new HashSet<string>(StringComparer.Ordinal);

        /// <param name="opened">The title as the mail's window opened; empty for none.</param>
        public DraftTitleMemory(string? opened)
        {
            _opened = opened ?? "";
        }

        /// <summary>The title the mail has now, and whose it is.</summary>
        public DraftTitle Read(string? now)
        {
            string title = now ?? "";
            return new DraftTitle(
                _opened, title,
                DraftTitle.Same(title, _opened) ? DraftTitleBy.Opened : _claudes.Contains(title.Trim()) ? DraftTitleBy.Claude : DraftTitleBy.Person);
        }

        /// <summary>
        /// Gives the mail the title an answer leaves it with (<see cref="DraftTitle.After"/>). All of Claude's are remembered,
        /// not only the last, because an earlier one can come back by an undo.
        /// </summary>
        /// <param name="item">The MailItem.</param>
        /// <param name="given">The title as Claude was given it for that answer.</param>
        /// <param name="named">The title the answer names; null for none.</param>
        /// <param name="window">The mail's window, in whose title box the person may be typing.</param>
        /// <returns>What the pane has to say of it; null when the title stays.</returns>
        public string? Put(object item, DraftTitle given, string? named, IntPtr window = default)
        {
            string? next = null;
            try
            {
                string there = MailTitle.Read(item, window);
                next = given.After(named, there);
                if (next == null)
                    return null;
                _claudes.Add(next.Trim());
                MailTitle.Set(item, next);
                return given.Told(there, next);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // The text is in. A title that Outlook does not take is no reason to say that it is not.
                return "Outlook did not take the title" + (next == null ? "" : " \"" + next.Trim() + "\"") + " (" + ComObjects.DescribeFailure(ex) + ").";
            }
        }
    }
}
