// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What the add-in's own signature choice does with a draft, and why.</summary>
    public enum SignatureAutoChoiceOutcome
    {
        /// <summary>
        /// The AI's choice goes in, from <see cref="SignatureAutoChoicePlan.Candidates"/>: replacing the draft's signature,
        /// or added where it has none (Q226). One candidate is the choice without asking the AI.
        /// </summary>
        Choose,

        /// <summary>The tick box is off.</summary>
        SettingOff,

        /// <summary>Policy disables signatures: nothing may be inserted.</summary>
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

    /// <summary>The add-in's plan for one draft: choose, among which signatures, or leave it, and why.</summary>
    public sealed class SignatureAutoChoicePlan
    {
        /// <summary>Creates the plan.</summary>
        public SignatureAutoChoicePlan(SignatureAutoChoiceOutcome outcome, IReadOnlyList<SignatureInfo> candidates)
        {
            Outcome = outcome;
            Candidates = candidates ?? Array.Empty<SignatureInfo>();
        }

        /// <summary>Choose, or why not.</summary>
        public SignatureAutoChoiceOutcome Outcome { get; }

        /// <summary>The signatures the AI may choose among; empty unless <see cref="Outcome"/> is Choose.</summary>
        public IReadOnlyList<SignatureInfo> Candidates { get; }
    }

    /// <summary>
    /// The add-in's own choice of a draft's signature (Q158, Q162 (b), decided 2026-11-17; narrowed by Q225, Q226 and
    /// Q231): under the tick box "Allow the AI to automatically choose the correct signature", on by default, the AI
    /// picks the signature - by the language of the mail being answered, for one - when the task pane has written or
    /// rewritten the body, and only then: nothing about a signature happens as a person opens, starts or edits a mail
    /// in Outlook by hand. It chooses from the signatures the sending account can use, may add one to a draft that has
    /// none (Q226), and chooses for that one message also while a policy or a deployed setting names a default, as
    /// Outlook lets a person do (Q231); the stored signatures and defaults it never changes, nor a mail as it is sent.
    /// With the box on, the signature in the draft may be replaced whoever chose it - the account's default, an agent's,
    /// one a person picked before the pane was used (Q248, the maintainer's words of 2026-12-21: "the signature may be
    /// changed. Even if the current version was chosen by an agent before"). Left alone is what a person changed after
    /// the pane put one in or while it was writing, a signature that holds words no signature file has
    /// (<see cref="MayBeReplaced"/>), and one that is the AI's choice already. The signatures
    /// come from <see cref="SignatureSelector.Candidates"/>, the rule the MCP server's drafts use; what is here is what
    /// only the add-in decides. Pure but for <see cref="MayBeReplaced"/> and <see cref="GoesIn"/>, which read the
    /// signature files, so T1 pins it (Q163 (a)).
    /// </summary>
    public static class SignatureAutoChoice
    {
        /// <summary>
        /// The tick box's value under <c>HKCU\Software\OutlookAI</c>: a DWORD, 0 for off. Absent is on -
        /// the maintainer's "(on by default)".
        /// </summary>
        public const string SettingValueName = "AutoChooseSignature";

        /// <summary>Whether the tick box is on: anything but a stored 0.</summary>
        public static bool IsOn(int? storedValue) => storedValue != 0;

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
        /// Whether the AI's choice goes into the draft, asked once the AI has answered (Q248): yes, whoever put the
        /// signature that is there - Outlook, as the account's default, an agent, or a person before the pane was used -
        /// unless it may hold a person's own words (<see cref="MayBeReplaced"/>), or it is the AI's choice already. That is
        /// the signature this pane put in, <paramref name="namePut"/>, or one whose words are those of the chosen
        /// signature's file and of no other candidate's: the letters and digits in order, since Word lays out spacing and
        /// punctuation its own way. Put in over itself, a signature would gain nothing and add steps to
        /// Word's undo list. Two signatures with the same words and as many pictures cannot be told
        /// apart in the draft, and a signature without words reads as none: the AI's choice goes in. Reads the
        /// candidates' files (<see cref="SignatureCatalog.TryReadPlainText"/>).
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

        /// <summary>
        /// Whether to put the AI's choice in, and from which signatures. Pure. The pane asks it after it wrote the body,
        /// and nothing else does (Q225).
        /// </summary>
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

        /// <summary>The letters and digits in order, and an emoji, which is two characters that are neither.</summary>
        private static string Words(string? text) =>
            new string((text ?? string.Empty).Where(c => char.IsLetterOrDigit(c) || char.IsSurrogate(c)).ToArray());
    }
}
