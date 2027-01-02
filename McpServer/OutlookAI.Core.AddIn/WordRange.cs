// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The small steps in a Word document that everything that reads or writes a draft is made of: the text between two positions, a
    /// paragraph, its mark, and text in the place of other text. Late-bound, and it knows nothing of signatures or quoted mails.
    /// </summary>
    internal static class WordRange
    {
        /// <summary>Word's built-in Normal style (<c>WdBuiltinStyle.wdStyleNormal</c>), whatever its name in the user's language.</summary>
        internal const int WdStyleNormal = -1;

        internal static string RangeText(object document, int start, int end)
        {
            if (end <= start)
            {
                return string.Empty;
            }

            dynamic doc = document;
            object? range = null;
            try
            {
                range = doc.Range(start, end);
                return (string?)((dynamic)range!).Text ?? string.Empty;
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        /// <summary>
        /// The whole document's text: the draft region, the signature and the quoted mail. Every picture, object and table end
        /// is a character of its own in it.
        /// </summary>
        internal static string ReadWholeText(object document)
        {
            object? content = null;
            try
            {
                content = ((dynamic)document).Content;
                return (string?)((dynamic)content!).Text ?? string.Empty;
            }
            finally
            {
                ComObjects.Release(content);
            }
        }

        /// <summary>The end of the document's content.</summary>
        internal static int GetDocumentEnd(object document)
        {
            dynamic doc = document;
            object? content = null;
            try
            {
                content = doc.Content;
                return (int)((dynamic)content!).End;
            }
            finally
            {
                ComObjects.Release(content);
            }
        }

        /// <summary>Whether a paragraph ends at <paramref name="position"/>, one that is hidden too.</summary>
        internal static bool IsParagraphMark(object document, int position) =>
            RangeText(document, position, position + 1) is var shown
                && (shown == "\r" || (shown.Length == 0 && TextWithCodes(document, position, position + 1) == "\r"));

        /// <summary>
        /// The text with what is hidden in it, one character for each position; of a field its code, and not what it shows.
        /// </summary>
        internal static string TextWithCodes(object document, int start, int end)
        {
            dynamic doc = document;
            object? range = null;
            object? retrieval = null;
            try
            {
                range = doc.Range(start, end);
                retrieval = ((dynamic)range!).TextRetrievalMode;
                ((dynamic)retrieval!).IncludeFieldCodes = true;
                ((dynamic)retrieval).IncludeHiddenText = true;
                return (string?)((dynamic)range).Text ?? string.Empty;
            }
            finally
            {
                ComObjects.Release(retrieval);
                ComObjects.Release(range);
            }
        }

        /// <summary>The paragraph that holds document position <paramref name="position"/>: its start, and its text, null when Word does not give it.</summary>
        internal static (int Start, string? Text) ParagraphAt(object document, int position)
        {
            dynamic doc = document;
            object? probe = null;
            object? paragraphs = null;
            object? paragraph = null;
            object? range = null;
            try
            {
                probe = doc.Range(position, position);
                paragraphs = ((dynamic)probe!).Paragraphs;
                paragraph = ((dynamic)paragraphs!).Item(1);
                range = ((dynamic)paragraph!).Range;
                return ((int)((dynamic)range!).Start, ComObjects.TryGetString(() => (string?)((dynamic)range!).Text));
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(paragraph);
                ComObjects.Release(paragraphs);
                ComObjects.Release(probe);
            }
        }

        /// <summary>The start of the paragraph that holds document position <paramref name="position"/>.</summary>
        internal static int ParagraphStartAt(object document, int position) => ParagraphAt(document, position).Start;

        /// <summary>How many there are in one of Word's lists, which is given back.</summary>
        internal static int CountOf(object collection)
        {
            try
            {
                return (int)((dynamic)collection).Count;
            }
            finally
            {
                ComObjects.Release(collection);
            }
        }

        internal static void InsertParagraphMark(object document, int position)
        {
            dynamic doc = document;
            object? at = null;
            try
            {
                at = doc.Range(position, position);
                ((dynamic)at!).InsertBefore("\r");
            }
            finally
            {
                ComObjects.Release(at);
            }
        }

        /// <summary>
        /// Puts <paramref name="text"/> in the place of <c>[start, end)</c>, to be seen. Two tables that touch in a mail's HTML
        /// Word keeps apart with a hidden paragraph, and what is put in that is hidden with it.
        /// </summary>
        internal static void PutText(object document, int start, int end, string text)
        {
            dynamic doc = document;
            object? range = null;
            try
            {
                range = doc.Range(start, end);
                ((dynamic)range!).Text = text;
                if (text.Length > 0 && Show(range!) && IsParagraphMark(document, start + text.Length))
                {
                    ComObjects.Release(range);
                    range = null;
                    range = doc.Range(start + text.Length, start + text.Length + 1);
                    _ = Show(range!);
                }
            }
            finally
            {
                ComObjects.Release(range);
            }

            static bool Show(object written)
            {
                object? font = null;
                try
                {
                    font = ((dynamic)written).Font;
                    bool hidden = (int)((dynamic)font!).Hidden != 0;
                    if (hidden)
                    {
                        ((dynamic)font).Hidden = 0;
                    }

                    return hidden;
                }
                finally
                {
                    ComObjects.Release(font);
                }
            }
        }

        /// <summary>
        /// Gives one stretch between objects its new text. A paragraph mark it has at either end and is to have again is left
        /// alone: the last one belongs to what follows, and a table or a signature below must not lose it.
        /// </summary>
        internal static void WriteGap(object document, DraftGap gap)
        {
            int start = gap.Start;
            int end = gap.End;
            string text = gap.Text;
            if (end > start && text.EndsWith("\r", StringComparison.Ordinal) && IsParagraphMark(document, end - 1))
            {
                end--;
                text = text.Substring(0, text.Length - 1);
            }

            if (end > start && text.StartsWith("\r", StringComparison.Ordinal) && IsParagraphMark(document, start))
            {
                start++;
                text = text.Substring(1);
            }

            if (end == start && text.Length == 0)
            {
                return;
            }

            PutText(document, start, end, text);
        }

        /// <summary>
        /// Makes the empty paragraphs that <paramref name="plan"/> needs for text above a table: one between two tables that
        /// stand right below each other, and with <paramref name="above"/> one above the table the region starts with. Returns
        /// how many there are now; for the one at the start 0 when Word would not, and the text then goes below that table,
        /// which the write reports (<see cref="DraftWritePlan.OutOfOrder"/>).
        /// </summary>
        internal static int MakeRoomForText(object document, ref IReadOnlyList<DraftObject> objects, DraftWritePlan plan, bool above)
        {
            int made = 0;
            for (int i = objects.Count - 1; i > 0; i--)
            {
                if (objects[i].Kind == DraftObjectKind.Table && objects[i - 1].Kind == DraftObjectKind.Table
                    && plan.Gaps[i].Start == plan.Gaps[i].End && plan.Gaps[i].Text.Length > 0)
                {
                    made += MakeRoomAbove(document, ref objects, i)
                        ? 1
                        : throw new DraftWriteException("Outlook could not make room between two tables");
                }
            }

            return above && MakeRoomAbove(document, ref objects, 0) ? made + 1 : made;
        }

        /// <summary>
        /// Puts an empty paragraph above the table at <paramref name="index"/> of <paramref name="objects"/>, where a position
        /// before it would be in its first cell. Splitting a table before its first row does that at the top of a mail, and
        /// nothing where a paragraph stands above the table: that one is ended a second time. False when Word would not.
        /// </summary>
        private static bool MakeRoomAbove(object document, ref IReadOnlyList<DraftObject> objects, int index)
        {
            int at = objects[index].Start;
            int end = GetDocumentEnd(document);
            object? range = null;
            object? tables = null;
            object? table = null;
            object? parted = null;
            try
            {
                if (at > 0 && IsParagraphMark(document, at - 1))
                {
                    InsertParagraphMark(document, at - 1);
                }
                else
                {
                    range = ((dynamic)document).Range(at, objects[index].End);
                    tables = ((dynamic)range!).Tables;
                    table = ((dynamic)tables!)[1];
                    parted = ((dynamic)table!).Split(1);
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(parted);
                ComObjects.Release(table);
                ComObjects.Release(tables);
                ComObjects.Release(range);
            }

            int grown = GetDocumentEnd(document) - end;
            if (grown == 0)
            {
                return false;
            }

            if (grown != 1 || !IsParagraphMark(document, at))
            {
                throw new DraftWriteException("Outlook could not make room above a table");
            }

            objects = objects.Select((o, i) => i < index ? o : o.MovedBy(1)).ToList();
            return true;
        }

        /// <summary>
        /// Takes off a paragraph what was set on it alone, and <paramref name="toNormal"/> gives it the Normal style. That it runs from
        /// right to left and stands at that side stays: Hebrew or Arabic text has it from the paragraph it was written in, and is not
        /// read well without.
        /// </summary>
        internal static void TakeOffItsLook(object paragraph, bool toNormal)
        {
            const int rightToLeft = 0;
            const int left = 0;
            const int right = 2;
            dynamic it = paragraph;
            bool keeps = ComObjects.TryGetValue(() => (int)it.ReadingOrder) == rightToLeft;
            int? side = keeps ? ComObjects.TryGetValue(() => (int)it.Alignment) : null;
            if (toNormal)
            {
                it.Style = WdStyleNormal;
            }

            it.Reset();
            if (!keeps)
            {
                return;
            }

            it.ReadingOrder = rightToLeft;
            if (side == left || side == right)
            {
                it.Alignment = side.Value;
            }
        }
    }
}
