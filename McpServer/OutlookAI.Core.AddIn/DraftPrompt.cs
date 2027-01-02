// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// One edit of a draft that is done: what was asked for, and what came back. <see cref="Label"/> is the instruction as it
    /// read when the edit ran, never one made again later: prompts can be edited, and Claude is told that this is what
    /// happened.
    /// </summary>
    public sealed class EditTurn
    {
        public EditTurn(string label, string? selected, string result)
        {
            Label = label ?? "";
            HadSelection = !string.IsNullOrEmpty(selected);
            Result = result ?? "";
        }

        /// <summary>The instruction the edit ran with, verbatim.</summary>
        public string Label { get; }

        /// <summary>Whether it was for a part of the draft that was selected, and not for all of it.</summary>
        public bool HadSelection { get; }

        /// <summary>What Claude answered, which is what went into the draft.</summary>
        public string Result { get; }
    }

    /// <summary>
    /// The words of the pane's requests. For an edit it knows what the conversation about the draft was told already
    /// (<see cref="DraftConversation"/>), so that a later message brings the draft as it stands and leaves out what did not
    /// change: the rules, the signature and the mail being answered. One draft has one, used by one request at a time.
    /// </summary>
    public sealed class DraftPrompt
    {
        private const string DraftLabel = "Draft";

        private readonly Func<PromptSection, string> _section;
        private readonly Dictionary<PromptSection, string> _rules = new Dictionary<PromptSection, string>();

        /// <summary>What the conversation was told of the mail around the draft, by the name of its section.</summary>
        private readonly Dictionary<string, string> _told = new Dictionary<string, string>(StringComparer.Ordinal);

        /// <summary>With the prompts as the person has them in Settings.</summary>
        public DraftPrompt()
            : this(PromptStore.Live.GetSection)
        {
        }

        internal DraftPrompt(Func<PromptSection, string> section)
        {
            _section = section;
        }

        /// <summary>
        /// The instruction of the three buttons with a text box: a bare "Draft" when the box is empty, else Draft: "what the
        /// person typed". The quotes keep it apart from the words around it.
        /// </summary>
        public static string LabelFor(string? instruction)
        {
            string typed = (instruction ?? "").Trim();
            return typed.Length == 0 ? DraftLabel : DraftLabel + ": \"" + typed + "\"";
        }

        // ===== An edit =====

        /// <summary>One call of a request to write or change the draft.</summary>
        /// <param name="label">The instruction: a button's own, or <see cref="LabelFor"/>.</param>
        /// <param name="history">The edits before this one.</param>
        /// <param name="round">The draft as this call is given it.</param>
        /// <param name="first">
        /// Whether these are the first words of a conversation, which knows nothing yet. A later message leaves the earlier
        /// edits out too: they are the conversation itself.
        /// </param>
        public string Edit(string label, IReadOnlyList<EditTurn>? history, DraftRound round, bool first)
        {
            if (first)
                Forget();
            DraftVersion draft = round.Draft;
            var prompt = new StringBuilder();
            if (!first)
            {
                prompt.AppendLine("The user goes on with the same email. Below is how it stands now, which takes the place of what you were given before. What is not repeated has not changed.");
                prompt.AppendLine();
            }

            AppendRules(prompt, draft);
            if (first && history != null && history.Count > 0)
                AppendHistory(prompt, history);

            if (draft.Title != null)
            {
                draft.Title.Append(prompt);
                prompt.AppendLine();
            }

            prompt.AppendLine("## Current Draft");
            prompt.AppendLine();
            if (string.IsNullOrWhiteSpace(draft.Text))
                prompt.AppendLine("(empty - write it from scratch)");
            else
            {
                if (round.StartsOver)
                    prompt.AppendLine(DraftRound.TypedIntoANewEmail);
                PromptFence.Append(prompt, draft.Text);
            }

            // How its format is written, and what the markers in it stand for when it has any. Not one of the sections a
            // person can edit: it is what the pane reads the answer by.
            prompt.AppendLine();
            prompt.AppendLine(DraftAnswer.Rules(draft.Text, draft.Selected));
            prompt.AppendLine();

            AppendWhenItChanged(prompt, "Signature", draft.Signature);
            AppendWhenItChanged(prompt, "Quoted Thread", draft.Thread);

            // The answer before this one and what the person changed since, when they did.
            round.AppendWhatChanged(prompt, knowsTheAnswer: !first);

            prompt.AppendLine("## Current Request");
            prompt.AppendLine();
            prompt.AppendLine("Action: " + label.Trim());
            prompt.AppendLine();
            if (round.Request.Length > 0)
            {
                prompt.AppendLine(round.Request);
                prompt.AppendLine();
            }

            if (string.IsNullOrWhiteSpace(draft.Selected))
            {
                prompt.AppendLine("Write the updated draft text only." + (draft.Title == null
                    ? "" : " The line for the title goes in front of it when the email gets another one."));
                return prompt.ToString();
            }

            prompt.AppendLine("The user selected this part of the draft. Your answer takes its place, and nothing else in the draft changes:");
            PromptFence.Append(prompt, draft.Selected);
            prompt.AppendLine();
            prompt.AppendLine("Write only the new text for that part. Do not repeat the text before or after it.");
            return prompt.ToString();
        }

        private void Forget()
        {
            _rules.Clear();
            _told.Clear();
        }

        /// <summary>
        /// The rules, from the sections a person can edit: the preamble always, and each of the others only when what it is
        /// about is there. Telling Claude that the quoted thread is kept when there is none invents one.
        /// </summary>
        private void AppendRules(StringBuilder prompt, DraftVersion draft)
        {
            bool wrote = AppendRule(prompt, PromptSection.Preamble, applies: true);
            wrote |= AppendRule(prompt, PromptSection.ReplyRules, !string.IsNullOrWhiteSpace(draft.Thread));
            wrote |= AppendRule(prompt, PromptSection.SignatureRule, !string.IsNullOrWhiteSpace(draft.Signature));
            if (wrote)
                prompt.AppendLine();
        }

        /// <summary>
        /// One section, unless the conversation has it. One that the person cleared, or whose signature or quoted mail is not
        /// there, writes nothing at all, no blank line either. Only when the conversation was told it before, it is told that it
        /// no longer applies: left out and no more, Claude would go on following it.
        /// </summary>
        private bool AppendRule(StringBuilder prompt, PromptSection section, bool applies)
        {
            string text = applies ? (_section(section) ?? "").Trim() : "";
            bool had = _rules.TryGetValue(section, out string? before);
            if (text == (before ?? ""))
                return false;
            if (text.Length == 0)
            {
                prompt.AppendLine("This no longer applies:");
                prompt.AppendLine(before);
                _rules.Remove(section);
                return true;
            }

            if (had)
                prompt.AppendLine("From now on, in place of what you were told about this:");
            prompt.AppendLine(text);
            _rules[section] = text;
            return true;
        }

        private static void AppendHistory(StringBuilder prompt, IReadOnlyList<EditTurn> history)
        {
            prompt.AppendLine("## Edit History");
            prompt.AppendLine();
            for (int i = 0; i < history.Count; i++)
            {
                // Trimmed at the ends, so that a blank line in a stored prompt does not end the heading.
                string label = history[i].Label.Trim();
                if (history[i].HadSelection)
                    label += " (only for the part of the draft that was selected then)";
                prompt.AppendLine("### Turn " + (i + 1).ToString(CultureInfo.InvariantCulture) + " - " + label);
                prompt.AppendLine("Result:");
                PromptFence.Append(prompt, history[i].Result);
                prompt.AppendLine();
            }
        }

        /// <summary>
        /// A section of something that belongs to the mail and is not the draft itself: whole in the first message that has
        /// it, in a later one only when it reads otherwise by then, and nothing where there is none.
        /// </summary>
        /// <param name="prompt">The prompt.</param>
        /// <param name="name">Its heading, which is also what it is remembered by.</param>
        /// <param name="now">What it is now; blank when the mail has none.</param>
        private void AppendWhenItChanged(StringBuilder prompt, string name, string now)
        {
            if (string.IsNullOrWhiteSpace(now))
                now = "";
            if (now == (_told.TryGetValue(name, out string? had) ? had : ""))
                return;
            _told[name] = now;
            prompt.AppendLine("## " + name + " (for context - do NOT include in your response)");
            prompt.AppendLine();
            if (now.Length == 0)
                prompt.AppendLine("(no longer in the email)");
            else
                PromptFence.Append(prompt, now);
            prompt.AppendLine();
        }

        // ===== The choice of a signature =====

        /// <summary>
        /// The question which of the installed signatures suits the draft best. The answer is one name, which the caller
        /// looks for among the installed ones.
        /// </summary>
        public static string ChooseSignature(IReadOnlyList<SignatureInfo> signatures, string? draft, string? thread, string? recipients)
        {
            return ChooseSignature(PromptStore.Live.GetSection(PromptSection.SignatureSelection), signatures, draft, thread, recipients);
        }

        internal static string ChooseSignature(
            string? instructions, IReadOnlyList<SignatureInfo> signatures, string? draft, string? thread, string? recipients)
        {
            var prompt = new StringBuilder();

            // The section a person can edit ends with the line that says how to answer, because that reads as one prompt.
            // Here that line goes last, behind the data, where it survives a long quoted mail; never in both places.
            string rules = WithoutItsLastLine(instructions);
            if (rules.Length > 0)
            {
                prompt.AppendLine(rules);
                prompt.AppendLine();
            }

            prompt.AppendLine("## Available Signatures (name + excerpt)");
            prompt.AppendLine();
            var list = new StringBuilder();
            foreach (SignatureInfo signature in signatures)
            {
                list.AppendLine("Name: " + signature.Name);
                if (!string.IsNullOrWhiteSpace(signature.Excerpt))
                    list.AppendLine("Excerpt: " + signature.Excerpt);
                list.AppendLine();
            }

            PromptFence.Append(prompt, list.ToString().TrimEnd());
            prompt.AppendLine();
            AppendContext(prompt, "Recipients", recipients, null);
            AppendContext(prompt, "Current Draft", draft, "(empty - nothing typed yet)");
            AppendContext(prompt, "Quoted Thread", thread, null);
            prompt.AppendLine(PromptDefaults.SignatureSelectionClosingLine);
            return prompt.ToString();
        }

        private static void AppendContext(StringBuilder prompt, string name, string? text, string? empty)
        {
            bool none = string.IsNullOrWhiteSpace(text);
            if (none && empty == null)
                return;
            prompt.AppendLine("## " + name);
            prompt.AppendLine();
            if (none)
                prompt.AppendLine(empty);
            else
                PromptFence.Append(prompt, text);
            prompt.AppendLine();
        }

        /// <summary>In either case: a person who typed that line again may have written its capitals otherwise.</summary>
        private static string WithoutItsLastLine(string? text)
        {
            string trimmed = (text ?? "").Trim();
            string last = PromptDefaults.SignatureSelectionClosingLine;
            return trimmed.EndsWith(last, StringComparison.OrdinalIgnoreCase)
                ? trimmed.Substring(0, trimmed.Length - last.Length).TrimEnd()
                : trimmed;
        }
    }
}
