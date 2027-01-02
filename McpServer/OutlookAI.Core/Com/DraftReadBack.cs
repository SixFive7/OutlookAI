// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>What a saved draft has to hold. A part that is null or false is not checked.</summary>
    internal sealed class DraftExpectation
    {
        /// <summary>The characters of the text the draft was to get (<see cref="DraftCharacters.Of"/>), or null.</summary>
        internal string? Text { get; set; }

        /// <summary>
        /// Whether more may stand where <see cref="Text"/> does, in any place: a table or drawing that stayed in the draft, whose
        /// text is not known to the letter.
        /// </summary>
        internal bool TextMayHaveMore { get; set; }

        /// <summary>The draft's own text from before, when it got no other; null when it did.</summary>
        internal string? KeptText { get; set; }

        /// <summary>
        /// Whether more may stand where <see cref="KeptText"/> does, among its words: Word does not give the text of a text box
        /// as the document's, and the stored draft has it.
        /// </summary>
        internal bool KeptTextMayHaveMore { get; set; }

        /// <summary>True when a signature was put in, or an HTML draft's own had to stay.</summary>
        internal bool Signature { get; set; }

        /// <summary>The text of the signature the draft had and had to keep; null when it had none, or gets another.</summary>
        internal string? SignatureText { get; set; }

        /// <summary>The text between the signature and the quoted mail, or the end, which stays there; null when there is none.</summary>
        internal string? BelowSignature { get; set; }

        /// <summary>The text of the quoted mail as it was before the text was written; null or empty when there was none.</summary>
        internal string? Quote { get; set; }

        /// <summary>Whether the draft has more below its quoted mail.</summary>
        internal bool MoreBelowQuote { get; set; }

        /// <summary>The subject, or null.</summary>
        internal string? Subject { get; set; }

        /// <summary>How many recipients of each kind - To, Cc, Bcc; null for a kind, or for all, that is not known.</summary>
        internal IReadOnlyList<int?>? Recipients { get; set; }

        /// <summary>
        /// Whether recipients were put in the place of others. Then a draft that does not say how many it has differs: one that
        /// was to go may be there still.
        /// </summary>
        internal bool RecipientsReplaced { get; set; }

        /// <summary>The least number of attachments: the draft may have others, a forwarded mail's or a signature's picture.</summary>
        internal int Attachments { get; set; }

        /// <summary>The least number of them that are surely files and no pictures in the text (<see cref="DraftBefore.FilesIn"/>).</summary>
        internal int Files { get; set; }

        /// <summary>The importance that was asked for (OlImportance), or null.</summary>
        internal int? Importance { get; set; }

        /// <summary>Whether a read receipt was asked for or asked not to be, or null.</summary>
        internal bool? ReadReceipt { get; set; }

        /// <summary>The names of the files that were asked for and Outlook refused, which the number may not show.</summary>
        internal IReadOnlyList<string> RefusedFiles { get; set; } = Array.Empty<string>();

        /// <summary>
        /// Whether such a file alone makes the draft another than was asked. It does for a new draft. An update that went
        /// well names it in its answer.
        /// </summary>
        internal bool RefusedFilesAreAnError { get; set; } = true;

        /// <summary>Whether the person has the draft open on the screen, where they can type while it is changed.</summary>
        internal bool OnScreen { get; set; }

        /// <summary>
        /// What an updated draft's body has to hold: the new text, or the one it had, and every part the update did not replace,
        /// as the open document had them right before the first change.
        /// </summary>
        /// <param name="newText">The new text's characters, or null when the text stays.</param>
        /// <param name="signaturePutIn">Whether a signature was put in, in the place of the one there was.</param>
        /// <param name="signatureTakenOut">Whether the one there was had to go.</param>
        /// <param name="before">The stored draft before the update.</param>
        /// <param name="opened">The open document before the update.</param>
        /// <param name="objects">What became of the pictures, tables and other objects the draft held.</param>
        internal static DraftExpectation OfAnUpdate(
            string? newText, bool signaturePutIn, bool signatureTakenOut, DraftBefore before, DraftAsOpened opened,
            DraftWriteReport? objects = null)
        {
            bool keepsSignature = !signaturePutIn && !signatureTakenOut && HoldsSomething(opened.Signature);
            string? own = null;
            bool ownMayHaveMore = opened.OnScreen || before.OwnText == null;
            bool textMayHaveMore = false;
            if (newText != null)
            {
                newText = WithWhatStayed(newText, before, opened, objects ?? DraftWriteReport.Nothing, out textMayHaveMore);
            }
            else if (opened.TextAfter != null)
            {
                // Something was taken out of the text, which only the document can say how it reads since.
                own = opened.TextAfter;
                ownMayHaveMore = true;
            }
            else
            {
                // A hidden draft's own text is compared with what was stored, like with like. In a window the person has open the
                // draft held what was typed there and not saved yet, which only the document knew.
                own = opened.OnScreen || before.OwnText == null ? opened.TextAsStored : before.OwnText;
                if (signatureTakenOut && HoldsSomething(opened.BelowSignature))
                {
                    own += "\n" + opened.BelowSignature;
                }
            }

            return new DraftExpectation
            {
                Text = newText,
                TextMayHaveMore = textMayHaveMore,
                KeptText = own,
                KeptTextMayHaveMore = ownMayHaveMore,
                Signature = signaturePutIn || (keepsSignature && before.Html != null),
                SignatureText = keepsSignature ? opened.Signature : null,
                BelowSignature = !signatureTakenOut && HoldsSomething(opened.BelowSignature) ? opened.BelowSignature : null,
                Quote = opened.Quote,
                MoreBelowQuote = HoldsSomething(opened.BelowQuote),
                OnScreen = opened.OnScreen,
            };
        }

        /// <summary>
        /// The new text with that of the tables that stayed beside it, in the order the document has them. It is known to the
        /// letter when the stored draft and its open document had the same letters before; where they had not - what the person
        /// typed and did not save, the text of a text box, which Word gives to nobody - only the new text is looked for.
        /// </summary>
        private static string WithWhatStayed(
            string newText, DraftBefore before, DraftAsOpened opened, DraftWriteReport objects, out bool mayHaveMore)
        {
            mayHaveMore = objects.Kept.Count > 0 && (objects.KeptText == null || opened.OnScreen || before.OwnText == null
                || !DraftReadBack.SameText(DraftCharacters.Of(before.OwnText), DraftCharacters.Of(opened.TextAsStored)));
            if (mayHaveMore || objects.Kept.Count == 0)
            {
                return newText;
            }

            string all = newText + DraftCharacters.Of(objects.KeptText);
            string written = DraftCharacters.Of(opened.TextAfter);
            return DraftReadBack.SameText(all, written) ? written : all;
        }

        /// <summary>A picture is one character of no letter; a bookmark over nothing, or over an empty line, holds nothing.</summary>
        private static bool HoldsSomething(string? text) => text != null && text.Any(c => !char.IsWhiteSpace(c) && c != CellEnd);

        /// <summary>What Word ends a table's cell with.</summary>
        private const char CellEnd = '\a';
    }

    /// <summary>What a draft was found to hold, opened again from the mailbox after its last save.</summary>
    internal sealed class StoredDraft
    {
        private StoredBody? _body;

        /// <summary>The item's HTML; null for a plain-text or rich-text draft, whose text is <see cref="PlainText"/>.</summary>
        internal string? Html { get; set; }

        /// <summary>That HTML, read; null where there is none.</summary>
        internal StoredBody? Body => _body ??= Html == null ? null : StoredBody.OfHtml(Html);

        /// <summary>The text of a draft in a format that stores none of Outlook's markers in HTML.</summary>
        internal string? PlainText { get; set; }

        internal string? Subject { get; set; }

        /// <summary>How many recipients of each kind, or null when Outlook would not say.</summary>
        internal IReadOnlyList<int>? Recipients { get; set; }

        /// <summary>How many attachments, or null when Outlook would not say.</summary>
        internal int? Attachments { get; set; }

        /// <summary>How many of them are surely files (<see cref="DraftBefore.FilesIn"/>), or null.</summary>
        internal int? Files { get; set; }

        /// <summary>OlImportance, or null when Outlook would not say.</summary>
        internal int? Importance { get; set; }

        /// <summary>Whether it asks for a read receipt, or null when Outlook would not say.</summary>
        internal bool? ReadReceipt { get; set; }
    }

    /// <summary>
    /// Whether a saved draft is the draft that was asked for. Every draft is read back, and one that is not what was asked is an
    /// error that says so. Here is the part that asks Outlook nothing; <c>OutlookComSession</c> opens the draft again and hands
    /// over what it holds.
    /// <para>
    /// Only letters and digits are compared. Word writes the HTML that is stored, with spaces, line breaks, tags and list marks
    /// of its own, while the letters and digits of the text stay as asked, in order (seen on Office LTSC 2024 in about 900
    /// drafts: plain and HTML text, tables and lists, with and without signature and quote). Case is left out, and the same
    /// letters in another order pass, because Word may put a table's caption elsewhere. Lost text, half a text, an old text still
    /// there and keys that landed in it all change the letters.
    /// </para>
    /// </summary>
    internal static class DraftReadBack
    {
        /// <summary>
        /// How much of the quoted mail's end, and of its start, is looked for in a draft without markers. Word leaves the odd
        /// thing out of a long quote (a form's fields), so the whole of it is not compared.
        /// </summary>
        private const int QuoteCharactersCompared = 80;

        /// <summary>
        /// The parts that differ as one text, with behind them whether the draft is open on the screen and the names of the
        /// refused files, each after a character no file name can have. <see cref="NamesOf"/> takes them apart again.
        /// </summary>
        internal static string Write(IReadOnlyList<string> parts, DraftExpectation asked) =>
            string.Join("|", new[] { string.Join(", ", parts), asked.OnScreen ? OpenOnScreen : string.Empty }.Concat(asked.RefusedFiles));

        /// <summary>The three things <see cref="Write"/> wrote.</summary>
        internal static (string Parts, bool OnScreen, IReadOnlyList<string> RefusedFiles) NamesOf(string written)
        {
            string[] names = written.Split('|');
            return (names[0], names.Skip(1).FirstOrDefault() == OpenOnScreen, names.Skip(2).ToArray());
        }

        private const string OpenOnScreen = "open";

        /// <summary>The parts (<see cref="DraftPart"/>) in which <paramref name="stored"/> is not what was asked; empty when it is.</summary>
        internal static IReadOnlyList<string> Differences(DraftExpectation asked, StoredDraft stored)
        {
            List<string> different = new List<string>();
            CompareBody(asked, stored, different);
            if (asked.Subject != null && !SameText(DraftCharacters.Of(asked.Subject), DraftCharacters.Of(stored.Subject)))
            {
                different.Add(DraftPart.Subject);
            }

            if (stored.Recipients == null ? asked.RecipientsReplaced : asked.Recipients != null && !SameCounts(asked.Recipients, stored.Recipients))
            {
                different.Add(DraftPart.Recipients);
            }

            if ((asked.RefusedFilesAreAnError && asked.RefusedFiles.Count > 0) || stored.Attachments < asked.Attachments || stored.Files < asked.Files)
            {
                different.Add(DraftPart.Attachments);
            }

            // One that does not read is not known to be as asked.
            if (asked.Importance != null && stored.Importance != asked.Importance)
            {
                different.Add(DraftPart.Importance);
            }

            if (asked.ReadReceipt != null && stored.ReadReceipt != asked.ReadReceipt)
            {
                different.Add(DraftPart.ReadReceipt);
            }

            return different;
        }

        private static void CompareBody(DraftExpectation asked, StoredDraft stored, List<string> different)
        {
            bool quote = DraftCharacters.Of(asked.Quote).Length > 0;
            bool signature = asked.Signature || DraftCharacters.Of(asked.SignatureText).Length > 0;
            if (asked.Text == null && asked.KeptText == null && !signature && !quote)
            {
                return;
            }

            StoredBody? html = stored.Body;
            if (html == null || !html.Marked)
            {
                CompareUnmarkedBody(asked, html, html == null ? OutlookText.Of(stored.PlainText) : OutlookText.Of(html.Before), different);
                return;
            }

            if (!HasTheText(asked, html.Before))
            {
                different.Add(DraftPart.Text);
            }

            if (signature && !html.Signature)
            {
                different.Add(DraftPart.Signature);
            }

            if (quote && !html.Quote)
            {
                different.Add(DraftPart.Quote);
            }
        }

        /// <summary>
        /// A body with no marker of Outlook's: a plain-text or rich-text draft, which shows none, or an HTML one
        /// (<paramref name="html"/>) with neither part. Here the parts are told by their words, one after the other.
        /// </summary>
        private static void CompareUnmarkedBody(DraftExpectation asked, StoredBody? html, OutlookText all, List<string> different)
        {
            bool keptSignature = DraftCharacters.Of(asked.SignatureText).Length > 0;
            IReadOnlyList<string> quoted = OutlookText.WordsOf(asked.Quote);
            bool quote = quoted[0].Length > 0;
            IReadOnlyList<string> belowSignature = OutlookText.WordsOf(asked.BelowSignature);
            bool below = asked.Signature || keptSignature || belowSignature[0].Length > 0 || quote;

            // Where the text can end; nowhere when it is not what the body starts with, or is not all there is when nothing
            // was to come below it.
            IReadOnlyCollection<int> ends = new[] { 0 };
            bool endKnown = (asked.Text != null && !asked.TextMayHaveMore) || (asked.KeptText != null && !asked.KeptTextMayHaveMore);
            if (endKnown)
            {
                IReadOnlyList<string> wanted = asked.Text != null ? new[] { asked.Text } : OutlookText.WordsOf(asked.KeptText);
                int[] found = wanted.SelectMany(w => all.EndsOf(w, 0)).Distinct().ToArray();
                bool right = below
                    ? found.Length > 0
                    : found.Contains(all.Characters.Length) || wanted.Any(w => SameText(w, all.Characters) || SameText(w, all.WithoutAdditions));
                ends = right && found.Length > 0 ? found : ends;
                endKnown = right;
                if (!right)
                {
                    different.Add(DraftPart.Text);
                }
            }
            else if (!HasTheText(asked, all.Characters))
            {
                different.Add(DraftPart.Text);
            }

            // One put into a plain-text or rich-text draft is in the same document as the text, which is saved whole, so the
            // text's being there speaks for it. Word always stores its marker in HTML.
            IReadOnlyList<string> signatures = keptSignature ? OutlookText.WordsOf(asked.SignatureText) : Array.Empty<string>();
            if (html != null ? asked.Signature || keptSignature : keptSignature && !signatures.Any(s => ends.Any(e => all.Has(s, e))))
            {
                different.Add(DraftPart.Signature);
            }

            IEnumerable<string> quoteEnds = quoted.Select(q => q.Substring(Math.Max(0, q.Length - QuoteCharactersCompared)));
            if (quote && !quoteEnds.Any(q => asked.MoreBelowQuote ? ends.Any(e => all.Has(q, e)) : all.EndsWith(q)))
            {
                different.Add(DraftPart.Quote);
            }

            // What stood below the text - the signature, or else what is below that, or else the quote - begins where the text
            // ends: anything else there was not asked for.
            IEnumerable<string> next = keptSignature ? signatures
                : belowSignature[0].Length > 0 ? belowSignature
                : quoted.Select(q => q.Substring(0, Math.Min(QuoteCharactersCompared, q.Length)));
            if (endKnown && below && !asked.Signature && different.Count == 0
                && !next.Any(n => ends.Any(e => all.EndsOf(n, e).Count > 0)))
            {
                different.Add(DraftPart.Text);
            }
        }

        /// <summary>Whether <paramref name="stored"/>, all of it, is the text the draft was to get or to keep.</summary>
        private static bool HasTheText(DraftExpectation asked, string stored)
        {
            if (asked.Text != null)
            {
                return asked.TextMayHaveMore ? HoldsLetters(stored, asked.Text) : SameText(asked.Text, stored);
            }

            return asked.KeptText == null
                || OutlookText.WordsOf(asked.KeptText).Any(w => asked.KeptTextMayHaveMore ? HoldsInOrder(stored, w) : SameText(w, stored));
        }

        /// <summary>Whether every character of <paramref name="part"/> is in <paramref name="text"/>, in that order.</summary>
        private static bool HoldsInOrder(string text, string part)
        {
            int found = 0;
            for (int i = 0; i < text.Length && found < part.Length; i++)
            {
                if (text[i] == part[found])
                {
                    found++;
                }
            }

            return found == part.Length;
        }

        /// <summary>Whether <paramref name="text"/> has every character of <paramref name="part"/>, as many of each and in any order.</summary>
        private static bool HoldsLetters(string text, string part)
        {
            Dictionary<char, int> left = text.GroupBy(c => c).ToDictionary(g => g.Key, g => g.Count());
            return part.GroupBy(c => c).All(g => left.TryGetValue(g.Key, out int count) && count >= g.Count());
        }

        /// <summary>The same letters and digits in the same order, or the same number of each in another.</summary>
        internal static bool SameText(string asked, string stored)
        {
            if (asked.Length != stored.Length)
            {
                return false;
            }

            if (string.Equals(asked, stored, StringComparison.Ordinal))
            {
                return true;
            }

            char[] a = asked.ToCharArray();
            char[] b = stored.ToCharArray();
            Array.Sort(a);
            Array.Sort(b);
            for (int i = 0; i < a.Length; i++)
            {
                if (a[i] != b[i])
                {
                    return false;
                }
            }

            return true;
        }

        private static bool SameCounts(IReadOnlyList<int?> asked, IReadOnlyList<int> stored) =>
            asked.Zip(stored, (wanted, there) => wanted == null || wanted == there).All(same => same);
    }
}
