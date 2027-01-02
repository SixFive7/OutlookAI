// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>How the empty paragraph above a quoted message's header block is had (<see cref="QuoteSlotRules.Decide"/>).</summary>
    public enum QuoteSlotAction
    {
        /// <summary>The paragraph directly above the header block is empty: the text goes at its start, and it stays.</summary>
        UseLastParagraph = 0,

        /// <summary>The paragraph above holds text: an empty paragraph is split off its end, with its formatting.</summary>
        SplitLastParagraph = 1,

        /// <summary>
        /// The header block is the document's first paragraph, or a table ends right above it: an empty paragraph is put before
        /// it, unformatted.
        /// </summary>
        InsertAboveTheBlock = 2,
    }

    /// <summary>
    /// Where the text and signature of a reply or forward go: in the empty paragraphs that <c>Reply()</c> and <c>Forward()</c>
    /// leave above the quoted mail's header block, never in the block itself, whose first paragraph has the separator line as
    /// its top border. <see cref="ComposeDocument"/> applies these rules to the document.
    /// </summary>
    public static class QuoteSlotRules
    {
        /// <summary>
        /// Whether a paragraph's text, its mark included, holds nothing a person wrote: only white space, no-break spaces and
        /// marks. Outlook's own empty paragraph (<c>&lt;o:p&gt;&amp;nbsp;&lt;/o:p&gt;</c>) is one.
        /// </summary>
        public static bool IsBlankParagraphText(string? text)
        {
            if (text == null)
            {
                return false;
            }

            foreach (char c in text)
            {
                if (!char.IsWhiteSpace(c) && c != ' ' && c != '​' && c != '﻿')
                {
                    return false;
                }
            }

            return true;
        }

        /// <summary>
        /// How to have the empty paragraph above the header block, given where the block's first paragraph starts and the text
        /// of the paragraph right above it (null when that could not be read).
        /// </summary>
        public static QuoteSlotAction Decide(int headerParagraphStart, string? paragraphAbove)
        {
            // Word ends a cell and a row with U+0007: a paragraph put in before that one would stand in the table.
            if (headerParagraphStart <= 0 || paragraphAbove?.IndexOf('\a') >= 0)
            {
                return QuoteSlotAction.InsertAboveTheBlock;
            }

            return IsBlankParagraphText(paragraphAbove) ? QuoteSlotAction.UseLastParagraph : QuoteSlotAction.SplitLastParagraph;
        }
    }
}
