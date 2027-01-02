// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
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

        public bool InTitle { get; }

        /// <summary>What changed from one version of a draft to the next: the title, and whole lines at a time, first to last.</summary>
        public static IReadOnlyList<DraftChange> Between(DraftVersion before, DraftVersion now)
        {
            var changes = new List<DraftChange>();
            if (!before.HasTheTitleOf(now))
                changes.Add(new DraftChange((before.Title?.Now ?? "").Trim(), (now.Title?.Now ?? "").Trim(), inQuotedMail: false, inTitle: true));
            changes.AddRange(Lines(before.Text, now.Text).Select(c => new DraftChange(c.Was, c.Now, inQuotedMail: false)));
            changes.AddRange(Lines(before.Thread, now.Thread).Select(c => new DraftChange(c.Was, c.Now, inQuotedMail: true)));
            changes.RemoveAll(c => c.Was.Length == 0 && c.Now.Length == 0);
            return changes;
        }

        /// <summary>
        /// What was typed into a text, without what stood there before: whole lines that came, and of a line that was changed
        /// each stretch of words that came, a word that was changed among them. Empty when words only went.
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
            string[] old = Unnumbered(Pieces(was));
            string[] pieces = Pieces(became);
            string[] current = Unnumbered(pieces);
            var stretches = new List<StringBuilder>();
            int end = 0;
            foreach (DraftDiff.Change change in DraftDiff.Between(old, current))
            {
                // Of two texts that are too long to compare, a word that is in both is left out wherever it stands: what stood
                // there may not go.
                HashSet<string>? stood = DraftDiff.IsNotCompared(change) ? new HashSet<string>(old, StringComparer.Ordinal) : null;
                int from = change.New;

                // Blanks that stayed between two stretches are part of what was typed; words that stayed divide it.
                if (stretches.Count > 0 && Enumerable.Range(end, from - end).All(i => string.IsNullOrWhiteSpace(pieces[i])))
                    from = end;
                else
                    stretches.Add(new StringBuilder());
                end = change.New + change.NewCount;
                for (int i = from; i < end; i++)
                {
                    if (string.IsNullOrWhiteSpace(pieces[i]) || stood?.Contains(current[i]) != true)
                        stretches[stretches.Count - 1].Append(pieces[i]);
                }
            }

            return string.Join("\n", stretches.Select(stretch => stretch.ToString().Trim()).Where(words => words.Length > 0));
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

        private static string[] Pieces(string text)
        {
            return Piece.Matches(text).Cast<Match>().Select(m => m.Value).ToArray();
        }
    }
}
