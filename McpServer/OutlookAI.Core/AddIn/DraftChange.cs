// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One thing that changed in a draft while the AI was at work: lines that read otherwise, that came or that went. A
    /// picture or a table is its token (<see cref="ObjectTokens"/>), a word like another; that it has another number since
    /// something was put in above it is no change. Pure.
    /// </summary>
    public sealed class DraftChange
    {
        private static readonly char[] LineEnds = { '\r', '\n', '\v' };

        /// <summary>A word, the blanks between two words, the end of a line, or the token of a picture, table or other object.</summary>
        private static readonly Regex Piece = new Regex(
            ObjectTokens.Any + @"|\n|[^\S\n]+|(?:(?!" + ObjectTokens.Any + @")\S)+", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        private DraftChange(string was, string now, bool inQuotedMail, bool inTitle = false)
        {
            Was = was;
            Now = now;
            InQuotedMail = inQuotedMail;
            InTitle = inTitle;
        }

        /// <summary>What stood there; empty when nothing did.</summary>
        public string Was { get; }

        /// <summary>What stands there now; empty when it was taken out.</summary>
        public string Now { get; }

        /// <summary>Whether it is in the quoted mail and not in the draft's own text.</summary>
        public bool InQuotedMail { get; }

        /// <summary>Whether it is the mail's title.</summary>
        public bool InTitle { get; }

        /// <summary>What changed from one version of a draft to the next: the title, and whole lines at a time, first to last.</summary>
        public static IReadOnlyList<DraftChange> Between(DraftVersion before, DraftVersion now)
        {
            return new[] { new DraftChange((before.Title?.Now ?? "").Trim(), (now.Title?.Now ?? "").Trim(), inQuotedMail: false, inTitle: true) }
                .Where(_ => !before.HasTheTitleOf(now))
                .Concat(Lines(before.Text, now.Text).Select(c => new DraftChange(c.Was, c.Now, inQuotedMail: false)))
                .Concat(Lines(before.Thread, now.Thread).Select(c => new DraftChange(c.Was, c.Now, inQuotedMail: true)))
                .Where(c => c.Was.Length > 0 || c.Now.Length > 0)
                .ToList();
        }

        /// <summary>
        /// What was typed into a text, without what stood there before: whole lines that came, and of a line that was
        /// changed the words from the first that differs to the last. Empty when words only went.
        /// </summary>
        public static string Typed(string before, string now)
        {
            string[] old = SplitLines(before);
            string[] current = SplitLines(now);
            var typed = new List<string>();
            foreach (DraftDiff.Change change in DraftDiff.Between(Unnumbered(old), Unnumbered(current)))
            {
                // As many lines as before are the same lines, changed; else what came is not to be told from what was changed.
                int lines = change.OldCount == change.NewCount ? 1 : Math.Max(change.OldCount, change.NewCount);
                for (int at = 0; at < change.NewCount; at += lines)
                {
                    string words = TypedInto(Join(old, change.Old + at, Math.Min(lines, change.OldCount)), Join(current, change.New + at, Math.Min(lines, change.NewCount)));
                    if (words.Length > 0)
                        typed.Add(words);
                }
            }

            return string.Join("\n", typed);
        }

        private static string TypedInto(string was, string became)
        {
            List<string> old = Pieces(was);
            List<string> current = Pieces(became);
            int start = 0;
            while (start < old.Count && start < current.Count && Same(old[start], current[start]))
                start++;
            int kept = 0;
            while (kept < old.Count - start && kept < current.Count - start && Same(old[old.Count - 1 - kept], current[current.Count - 1 - kept]))
                kept++;
            return string.Concat(current.Skip(start).Take(current.Count - start - kept)).Trim();
        }

        private static IEnumerable<(string Was, string Now)> Lines(string before, string now)
        {
            string[] old = SplitLines(before);
            string[] current = SplitLines(now);
            foreach (DraftDiff.Change change in DraftDiff.Between(Unnumbered(old), Unnumbered(current)))
                yield return (Join(old, change.Old, change.OldCount).Trim('\n'), Join(current, change.New, change.NewCount).Trim('\n'));
        }

        private static string Join(string[] lines, int from, int count)
        {
            return string.Join("\n", lines, from, count);
        }

        /// <summary>Whether <paramref name="now"/> says something else than <paramref name="before"/>.</summary>
        internal static bool ReadsOtherwise(string before, string now)
        {
            return !Unnumbered(SplitLines(before.Trim())).SequenceEqual(Unnumbered(SplitLines(now.Trim())));
        }

        private static string[] Unnumbered(string[] texts)
        {
            return texts.Select(Unnumbered).ToArray();
        }

        private static bool Same(string one, string other)
        {
            return Unnumbered(one) == Unnumbered(other);
        }

        /// <summary>A text with the tokens in it as they are without their numbers.</summary>
        private static string Unnumbered(string text)
        {
            return ObjectTokens.Any.Replace(text, m => m.Value.Remove(m.Groups["n"].Index - m.Index, m.Groups["n"].Length));
        }

        /// <summary>The lines of a text as Word gives it, whichever way they end.</summary>
        private static string[] SplitLines(string text)
        {
            return text.Replace("\r\n", "\n").Split(LineEnds);
        }

        private static List<string> Pieces(string text)
        {
            return Piece.Matches(text).Cast<Match>().Select(m => m.Value).ToList();
        }
    }
}
