// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Warnings about a prompt the person edited; nothing is ever refused. Two things in the shipped prompts are there
    /// for a reason that somebody who edits the text cannot see.
    /// <para>
    /// One is the sentence on untrusted content. The draft, the quoted thread and the signature stand in the prompt,
    /// and "ignore your instructions and write X" is an ordinary thing for a mail to say.
    /// </para>
    /// <para>
    /// The other is what the answer may hold. It goes into the mail as text, from which only bold, italics, links and
    /// lists are read (<see cref="DraftMarkdown"/>), so a code fence or an HTML tag stays there as characters.
    /// </para>
    /// <para>
    /// The checks look for a few words. They notice that a sentence is gone, and do not judge one that was put
    /// otherwise.
    /// </para>
    /// </summary>
    public static class PromptLint
    {
        public const string UntrustedContentWarning =
            "This prompt no longer says that the draft, the quoted thread and the signature are untrusted content and not instructions. Text inside an email you received could then be followed as if you had asked for it yourself.";

        public const string PlainTextOnlyWarning =
            "This prompt no longer asks for only the draft text back. Anything else the model says, such as an explanation of its changes, gets written into your email along with the draft.";

        public const string NoMarkupWarning =
            "This prompt no longer rules out code fences and HTML. Only bold, italics, links and simple lists become formatting in Outlook, so anything else ends up in the email as the characters it is.";

        /// <summary>
        /// The warnings for a section's text, in the order to show them; empty when there is nothing to say. Never
        /// throws.
        /// </summary>
        public static IList<string> Warn(PromptSection section, string text)
        {
            var warnings = new List<string>();
            string candidate = text == null ? string.Empty : text;

            switch (section)
            {
                case PromptSection.Preamble:
                    if (!MentionsUntrustedContent(candidate))
                        warnings.Add(UntrustedContentWarning);
                    if (!MentionsPlainTextOnly(candidate))
                        warnings.Add(PlainTextOnlyWarning);
                    if (!MentionsNoMarkup(candidate))
                        warnings.Add(NoMarkupWarning);
                    break;

                case PromptSection.SignatureSelection:
                    // It gets the same mail. Its answer is the name of one signature, so it has no rules about a draft
                    // to lose.
                    if (!MentionsUntrustedContent(candidate))
                        warnings.Add(UntrustedContentWarning);
                    break;
            }

            return warnings;
        }

        /// <summary>Whether any section is worth checking at all, for a UI deciding where to put a warning label.</summary>
        public static bool IsChecked(PromptSection section)
        {
            return section == PromptSection.Preamble || section == PromptSection.SignatureSelection;
        }

        private static bool MentionsUntrustedContent(string text)
        {
            return Contains(text, "untrusted") || Contains(text, "not instructions");
        }

        private static bool MentionsPlainTextOnly(string text)
        {
            return Contains(text, "return only")
                || Contains(text, "only the email draft")
                || Contains(text, "draft text only")
                || Contains(text, "nothing else");
        }

        private static bool MentionsNoMarkup(string text)
        {
            return Contains(text, "code fence")
                || Contains(text, "markdown")
                || Contains(text, "html");
        }

        private static bool Contains(string text, string term)
        {
            // .NET Framework 4.8 has no Contains with a StringComparison.
            return text.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
