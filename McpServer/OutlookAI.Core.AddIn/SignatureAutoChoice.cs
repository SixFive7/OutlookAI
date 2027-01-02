// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What the add-in's own signature choice does with a draft, and why.</summary>
    public enum SignatureAutoChoiceOutcome
    {
        /// <summary>
        /// The AI's choice goes in, from <see cref="SignatureAutoChoicePlan.Candidates"/>: replacing the draft's signature, or
        /// added where it has none. One candidate is the choice without asking the AI.
        /// </summary>
        Choose,

        SettingOff,

        SignaturesDisabled,

        /// <summary>
        /// A person changed the signature after the pane put one in, or while it was writing, or may have typed in it
        /// (<see cref="SignatureAutoChoice.MayBeReplaced"/>): theirs stays.
        /// </summary>
        ChangedByPerson,

        /// <summary>
        /// The account can use no signature, or one while the draft has a signature already: nothing to choose
        /// between, and nothing to add.
        /// </summary>
        NothingToChooseBetween,
    }

    /// <summary>What the add-in does about one draft's signature: choose, among which signatures, or leave it, and why.</summary>
    public sealed class SignatureAutoChoicePlan
    {
        public SignatureAutoChoicePlan(SignatureAutoChoiceOutcome outcome, IReadOnlyList<SignatureInfo> candidates)
        {
            Outcome = outcome;
            Candidates = candidates ?? Array.Empty<SignatureInfo>();
        }

        public SignatureAutoChoiceOutcome Outcome { get; }

        /// <summary>Empty unless <see cref="Outcome"/> is Choose.</summary>
        public IReadOnlyList<SignatureInfo> Candidates { get; }
    }

    /// <summary>
    /// What only the add-in decides about a draft's signature, under the tick box "Allow the AI to automatically choose the
    /// correct signature". Once the task pane has written or rewritten the body, and only then, the AI picks the signature from
    /// those the sending account can use (<see cref="SignatureSelector.Candidates"/>), by the language of the mail being
    /// answered, for one. It may add one to a draft that has none, and chooses for that one message also while an administrator
    /// names a default, as Outlook lets a person do. The stored signatures and defaults never change by it.
    /// <para>
    /// The signature in the draft may be replaced whoever chose it: the account's default, an agent, or a person before the
    /// pane was used. Left alone is what a person changed after the pane put one in or while it was writing, a signature that
    /// holds words no signature file has (<see cref="MayBeReplaced"/>), and one that is the AI's choice already.
    /// </para>
    /// </summary>
    public static class SignatureAutoChoice
    {
        /// <summary>The tick box's value under <c>HKCU\Software\OutlookAI</c>: a DWORD, 0 for off. Absent is on.</summary>
        public const string SettingValueName = "AutoChooseSignature";

        /// <summary>
        /// Whether a person has changed the signature since the pane last put one in, or else since the pane's action
        /// began: the signature region's text now against its text then. Never, when there is no text to compare with.
        /// </summary>
        public static bool ChangedByPerson(string? regionNow, string? regionBefore)
        {
            if (regionBefore == null)
            {
                return false;
            }

            return !string.Equals(Normalize(regionNow), Normalize(regionBefore), StringComparison.Ordinal);
        }

        /// <summary>
        /// Whether the signature in the draft can go without taking a person's own words with it. Word takes text typed
        /// right in front of the signature into the signature's region, so the region can hold a whole paragraph of the
        /// mail, typed before the pane was used or between two edits, and replacing it deletes that paragraph. So nobody
        /// may have changed it since <paramref name="regionBefore"/>, and it must be a signature and nothing else
        /// (<see cref="IsNothingButASignature"/>).
        /// </summary>
        public static bool MayBeReplaced(
            string? regionNow, string? regionBefore, string? namePut, IReadOnlyList<SignatureInfo> candidates) =>
            !ChangedByPerson(regionNow, regionBefore) && IsNothingButASignature(regionNow, regionBefore, namePut, candidates);

        /// <summary>
        /// Whether the signature's region holds a signature and nothing else: what this pane put in and nobody touched
        /// since (<paramref name="namePut"/>, <paramref name="regionWhenPut"/>), or exactly the words of a candidate's
        /// file and no more pictures than it has. Anything else may be a person's own: typed or pasted before, in or after
        /// the signature, a line of it changed or taken out by hand, or a signature whose file has changed since, which
        /// reads just like that. "Select the best signature" asks before it replaces such a region
        /// (<see cref="DraftReplacement.SignatureQuestion"/>); the automatic choice leaves it. An empty region is no
        /// signature, and nothing is lost there.
        /// </summary>
        public static bool IsNothingButASignature(
            string? region, string? regionWhenPut, string? namePut, IReadOnlyList<SignatureInfo> candidates) =>
            (Words(region).Length == 0 && Pictures(region) == 0)
            || (namePut != null && regionWhenPut != null && !ChangedByPerson(region, regionWhenPut))
            || ReadingAs(region, candidates).Any();

        /// <summary>
        /// Whether the AI's choice goes into the draft, asked once the AI has answered: yes, unless the signature there may hold a
        /// person's own words (<see cref="MayBeReplaced"/>) or is the AI's choice already, which would gain nothing and add steps
        /// to Word's undo list. That is the signature this pane put in, <paramref name="namePut"/>, or one whose words are those of
        /// the chosen signature's file and of no other candidate's. Two signatures with the same words and as many pictures cannot
        /// be told apart in the draft, and a signature without words reads as none: the AI's choice goes in.
        /// </summary>
        public static bool GoesIn(
            SignatureInfo chosen, string? regionNow, string? regionBefore, string? namePut, IReadOnlyList<SignatureInfo> candidates)
        {
            if (chosen == null)
            {
                throw new ArgumentNullException(nameof(chosen));
            }

            if (!MayBeReplaced(regionNow, regionBefore, namePut, candidates)
                || string.Equals(chosen.Name, namePut, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            List<SignatureInfo> readAs = ReadingAs(regionNow, candidates).Take(2).ToList();
            return !(Words(regionNow).Length > 0 && readAs.Count == 1
                && string.Equals(readAs[0].Name, chosen.Name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Whether to put the AI's choice in, and from which signatures; asked after the pane wrote the body.</summary>
        public static SignatureAutoChoicePlan Plan(
            bool settingOn, SignatureCandidates candidates, bool draftHasSignature, bool changedByPerson)
        {
            if (candidates == null)
            {
                throw new ArgumentNullException(nameof(candidates));
            }

            if (!settingOn)
            {
                return Leave(SignatureAutoChoiceOutcome.SettingOff);
            }

            if (candidates.SignaturesDisabled)
            {
                return Leave(SignatureAutoChoiceOutcome.SignaturesDisabled);
            }

            if (changedByPerson)
            {
                return Leave(SignatureAutoChoiceOutcome.ChangedByPerson);
            }

            int usable = candidates.Usable.Count;
            if (usable == 0 || (usable == 1 && draftHasSignature))
            {
                return Leave(SignatureAutoChoiceOutcome.NothingToChooseBetween);
            }

            return new SignatureAutoChoicePlan(SignatureAutoChoiceOutcome.Choose, candidates.Usable);
        }

        /// <summary>
        /// The signature among <paramref name="signatures"/> that the AI's answer names: case-insensitive, as it stands,
        /// else without the quotes and the full stop a model may put around a name, else the only one that is the same name
        /// but for those. Null when it names none - the answer is the model's, so it is matched, never trusted.
        /// </summary>
        public static SignatureInfo? FindNamed(IReadOnlyList<SignatureInfo> signatures, string? answer)
        {
            if (signatures == null || answer == null || answer.Trim().Length == 0)
            {
                return null;
            }

            string bare = Bare(answer);
            SignatureInfo[] same = signatures.Where(s => string.Equals(Bare(s.Name), bare, StringComparison.OrdinalIgnoreCase)).ToArray();
            return same.FirstOrDefault(s => string.Equals(s.Name.Trim(), answer.Trim(), StringComparison.OrdinalIgnoreCase))
                ?? same.FirstOrDefault(s => string.Equals(s.Name, bare, StringComparison.OrdinalIgnoreCase))
                ?? (same.Length == 1 ? same[0] : null);
        }

        private static string Bare(string name) => name.Trim().Trim('"', '\'', '.');

        private static SignatureAutoChoicePlan Leave(SignatureAutoChoiceOutcome outcome) =>
            new SignatureAutoChoicePlan(outcome, Array.Empty<SignatureInfo>());

        private static string Normalize(string? regionText) => (regionText ?? string.Empty).Trim();

        /// <summary>
        /// The candidates the region can be: one of its files has exactly the region's words, and at least as many
        /// pictures. That is the file that goes into a mail, or the .txt, which Outlook puts in a plain-text mail and which
        /// spells a link's address out.
        /// </summary>
        private static IEnumerable<SignatureInfo> ReadingAs(string? region, IReadOnlyList<SignatureInfo>? candidates)
        {
            string words = Words(region);
            int pictures = Pictures(region);
            return (candidates ?? Array.Empty<SignatureInfo>()).Where(c => new[] { c.PreferredFilePath, c.TextPath }.Any(file =>
            {
                string? text = SignatureCatalog.TryReadPlainText(file, out int inFile);
                return text != null && string.Equals(Words(text), words, StringComparison.Ordinal) && pictures <= Pictures(text) + inFile;
            }));
        }

        /// <summary>
        /// The pictures and lines across the page in a text Word gives, which shows each as one of these characters. A
        /// slash of the text itself counts too, on both sides.
        /// </summary>
        private static int Pictures(string? text) => (text ?? string.Empty).Count(c => c is '/' or '\u0001' or '\uFFFC');

        /// <summary>
        /// What a person reads in a text, in order: letters with the marks on them, digits, emoji, and the signs that stand
        /// against one of those, as in <c>+31</c>, <c>10.00</c> and <c>a.b@example.com</c>. Word lays out spacing its own way, and a
        /// sign alone may be the mark of a list, which a file spells out and Word does not.
        /// </summary>
        private static string Words(string? text)
        {
            string spelled = new string((text ?? string.Empty).Where(c => !IsUnseen(c)).Select(AsInAFile).ToArray());
            try
            {
                // An accent on its letter or behind it is the same word.
                spelled = spelled.Normalize();
            }
            catch (ArgumentException)
            {
                // Half an emoji: the text is compared as it stands.
            }

            bool IsWordAt(int i) => i >= 0 && i < spelled.Length
                && (char.IsLetterOrDigit(spelled[i]) || char.IsSurrogate(spelled[i]) || IsMark(char.GetUnicodeCategory(spelled[i])));
            return new string(spelled.Where((c, i) =>
                IsWordAt(i) || ((char.IsPunctuation(c) || char.IsSymbol(c)) && (IsWordAt(i - 1) || IsWordAt(i + 1)))).ToArray());
        }

        private static bool IsMark(UnicodeCategory category) =>
            category is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark;

        /// <summary>What only says where a word may break or how an emoji is drawn: Word and HTML each write it their own way.</summary>
        private static bool IsUnseen(char c) =>
            c == '\u001F' || (c >= '\uFE00' && c <= '\uFE0F') || char.GetUnicodeCategory(c) == UnicodeCategory.Format;

        /// <summary>
        /// A character of Word's as a file has it: the hyphen that keeps a word together, the letter that a symbol font draws as a
        /// sign, and a space for a picture, which may be a slash, and for the end of a cell.
        /// </summary>
        private static char AsInAFile(char c) =>
            c is '\u001E' or '\u2011' ? '-'
            : c >= '\uF000' && c <= '\uF0FF' ? (char)(c - '\uF000')
            : c is '/' or '\uFFFC' || char.IsControl(c) ? ' '
            : c;
    }
}
