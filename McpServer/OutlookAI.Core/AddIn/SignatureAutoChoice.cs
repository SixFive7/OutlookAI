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

        /// <summary>A person changed the signature after the pane put one in, or while it was writing: theirs stays.</summary>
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
    /// the pane put one in or while it was writing, and a signature that is the AI's choice already. The signatures
    /// come from <see cref="SignatureSelector.Candidates"/>, the rule the MCP server's drafts use; what is here is what
    /// only the add-in decides. Pure but for <see cref="GoesIn"/>, which reads the signature files, so T1 pins it
    /// (Q163 (a)).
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
        /// Whether the AI's choice goes into the draft, asked once the AI has answered (Q248): yes, whoever put the
        /// signature that is there - Outlook, as the account's default, an agent, or a person before the pane was used -
        /// unless a person changed it since <paramref name="regionBefore"/>, or it is the AI's choice already. That is
        /// the signature this pane put in, <paramref name="namePut"/>, or one whose words are those of the chosen
        /// signature's file and of no other candidate's: the letters and digits in order, since Word lays out spacing,
        /// punctuation and pictures its own way. Put in over itself, a signature would gain nothing and add steps to
        /// Word's undo list. Two signatures with the same words, told apart by their pictures alone, cannot be told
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

            if (ChangedByPerson(regionNow, regionBefore) || string.Equals(chosen.Name, namePut, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string words = Words(regionNow);
            List<SignatureInfo> readAs = (candidates ?? Array.Empty<SignatureInfo>())
                .Where(c => words.Length > 0 && string.Equals(Words(SignatureCatalog.TryReadPlainText(c.PreferredFilePath)), words, StringComparison.Ordinal))
                .Take(2)
                .ToList();
            return !(readAs.Count == 1 && string.Equals(readAs[0].Name, chosen.Name, StringComparison.OrdinalIgnoreCase));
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
        /// The signature among <paramref name="signatures"/> that the AI's answer names: case-insensitive,
        /// with the quotes and the full stop a model may put around a name taken off. Null when it names
        /// none - the answer is the model's, so it is matched, never trusted.
        /// </summary>
        public static SignatureInfo? FindNamed(IReadOnlyList<SignatureInfo> signatures, string? answer)
        {
            if (signatures == null || answer == null || answer.Trim().Length == 0)
            {
                return null;
            }

            string trimmed = answer.Trim().Trim('"', '\'', '.');
            foreach (SignatureInfo signature in signatures)
            {
                if (string.Equals(signature.Name, trimmed, StringComparison.OrdinalIgnoreCase))
                {
                    return signature;
                }
            }

            return null;
        }

        private static SignatureAutoChoicePlan Leave(SignatureAutoChoiceOutcome outcome) =>
            new SignatureAutoChoicePlan(outcome, Array.Empty<SignatureInfo>());

        private static string Normalize(string? regionText) => (regionText ?? string.Empty).Trim();

        private static string Words(string? text) => new string((text ?? string.Empty).Where(char.IsLetterOrDigit).ToArray());
    }
}
