// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Has the empty paragraph above the quoted mail's header block, in the document, as <see cref="QuoteSlotRules"/> says: where the
    /// text and the signature of a reply or forward go.
    /// </summary>
    internal static class QuoteSlot
    {
        /// <summary>
        /// The start of the empty paragraph directly above the quoted mail's header block: where the text and signature go, and
        /// which then stays as the blank line between them and the quote. <c>Reply()</c> and <c>Forward()</c> leave two empty
        /// paragraphs there. The block's first paragraph, where <c>_MailOriginal</c> starts, has the separator line as its top
        /// border, and text written in it would stand under that line.
        /// <para>
        /// When the paragraph above the block is not empty, because someone typed right above the quote, an empty one is split off
        /// its end, with its formatting. When the block is the document's first paragraph, or a table ends right above it, an empty
        /// one is put before it and loses the formatting it copied from the block (<see cref="QuoteSlotRules"/>).
        /// </para>
        /// Word takes what is put in at <c>_MailOriginal</c>'s start into it: the caller puts the mark right
        /// (<c>ComposeDocument.KeepTheQuotesMark</c>).
        /// </summary>
        internal static int PrepareSlotAboveQuote(object document, int originalStart)
        {
            originalStart = GiveTheQuoteItsOwnParagraph(document, originalStart);
            int headerStart = WordRange.ParagraphStartAt(document, originalStart);
            (int lastStart, string? last) = headerStart > 0 ? WordRange.ParagraphAt(document, headerStart - 1) : (0, null);

            switch (QuoteSlotRules.Decide(headerStart, last))
            {
                case QuoteSlotAction.UseLastParagraph:
                    return lastStart;

                case QuoteSlotAction.SplitLastParagraph:
                    // Before the paragraph's own mark: its text keeps its paragraph, and an empty one is left above the block.
                    WordRange.InsertParagraphMark(document, headerStart - 1);
                    return headerStart;

                default:
                    WordRange.InsertParagraphMark(document, headerStart);
                    TakeOffTheBlocksLook(document, headerStart);
                    return headerStart;
            }
        }

        /// <summary>
        /// The same for a text of which only what differs from the draft is written: what a person typed in the paragraph right
        /// above the header block stays in it, and no empty one is put below it at every edit.
        /// </summary>
        internal static int EndOfDraftAboveQuote(object document, int originalStart)
        {
            originalStart = GiveTheQuoteItsOwnParagraph(document, originalStart);
            int headerStart = WordRange.ParagraphStartAt(document, originalStart);
            bool endsRightAboveIt = headerStart > 0 && headerStart == originalStart
                && QuoteSlotRules.Decide(headerStart, WordRange.ParagraphAt(document, headerStart - 1).Text) == QuoteSlotAction.SplitLastParagraph;
            return endsRightAboveIt ? headerStart : PrepareSlotAboveQuote(document, originalStart);
        }

        /// <summary>
        /// Text a person has in the header block's own paragraph, having taken out the line between the two, becomes a paragraph
        /// of its own above the block. Otherwise it would not count as the draft's, and an edit would write its text above it once
        /// more. Returns where the quoted mail starts then.
        /// </summary>
        private static int GiveTheQuoteItsOwnParagraph(object document, int originalStart)
        {
            int start = WordRange.ParagraphStartAt(document, originalStart);
            if (start == originalStart || QuoteSlotRules.IsBlankParagraphText(WordRange.RangeText(document, start, originalStart)))
            {
                return originalStart;
            }

            WordRange.InsertParagraphMark(document, originalStart);
            TakeOffTheBlocksLook(document, start);
            return originalStart + 1;
        }

        /// <summary>
        /// A paragraph split off the header block copies its look, the separator line above it included: takes that off the one
        /// at <paramref name="position"/>. Best-effort: the text still goes above the block, perhaps with its line.
        /// </summary>
        private static void TakeOffTheBlocksLook(object document, int position)
        {
            object? at = null;
            object? paragraphs = null;
            object? paragraph = null;
            object? borders = null;
            try
            {
                at = ((dynamic)document).Range(position, position);
                paragraphs = ((dynamic)at!).Paragraphs;
                paragraph = ((dynamic)paragraphs!).Item(1);
                WordRange.TakeOffItsLook(paragraph!, toNormal: false);
                borders = ((dynamic)paragraph!).Borders;
                ((dynamic)borders!).Enable = 0;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
            finally
            {
                ComObjects.Release(borders);
                ComObjects.Release(paragraph);
                ComObjects.Release(paragraphs);
                ComObjects.Release(at);
            }
        }
    }
}
