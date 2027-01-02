// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The writes into the draft region, as text and as HTML.</summary>
    public static partial class ComposeDocument
    {
        /// <summary>
        /// Writes a plain-text body into the draft region, laid out as <paramref name="layout"/> says. The region ends where the
        /// signature begins, or, without one, where the quoted mail does; neither is changed.
        /// <para>
        /// With neither of them, <paramref name="replaceToEndWhenNoBoundary"/> has the text take the place of the whole document,
        /// but for Word's last paragraph mark, which cannot be deleted. Without it the text goes above what is there.
        /// </para>
        /// </summary>
        public static (bool Inserted, string? Error) WriteDraftText(
            object document, string text, DraftTextLayout layout, bool replaceToEndWhenNoBoundary)
        {
            return WriteDraftText(document, text, layout, replaceToEndWhenNoBoundary, DraftWriteOptions.KeepEverything, out _);
        }

        /// <summary>
        /// As the other <see cref="WriteDraftText(object, string, DraftTextLayout, bool)"/>, taking out what
        /// <paramref name="options"/> names, and saying in <paramref name="report"/> what became of the draft's objects. The
        /// text may name them with their tokens (<see cref="ObjectTokens"/>) to say what goes above and below each.
        /// </summary>
        public static (bool Inserted, string? Error) WriteDraftText(
            object document, string text, DraftTextLayout layout, bool replaceToEndWhenNoBoundary, DraftWriteOptions options,
            out DraftWriteReport report)
        {
            return WriteDraftRegion(document, text ?? string.Empty, null, layout, replaceToEndWhenNoBoundary, options, out report);
        }

        /// <summary>
        /// Writes an already-normalized HTML body into the draft region, which is cleared first. It goes in with
        /// <c>Range.InsertFile</c> from a temporary .htm file, so that Word's own converter makes headings, lists and tables of it.
        /// Otherwise as <see cref="WriteDraftText(object, string, DraftTextLayout, bool)"/>.
        /// </summary>
        public static (bool Inserted, string? Error) WriteDraftHtml(
            object document, string html, bool replaceToEndWhenNoBoundary)
        {
            return WriteDraftHtml(document, html, replaceToEndWhenNoBoundary, DraftWriteOptions.KeepEverything, out _);
        }

        /// <summary>
        /// As the other <see cref="WriteDraftHtml(object, string, bool)"/>, taking out what <paramref name="options"/>
        /// names, and saying in <paramref name="report"/> what became of the draft's objects. The new body goes above the
        /// first of those that stay.
        /// </summary>
        public static (bool Inserted, string? Error) WriteDraftHtml(
            object document, string html, bool replaceToEndWhenNoBoundary, DraftWriteOptions options, out DraftWriteReport report)
        {
            return WriteDraftRegion(
                document, null, html ?? string.Empty, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary, options, out report);
        }

        /// <summary>
        /// Takes the objects <paramref name="options"/> names out of the draft region and leaves its text alone. Otherwise as
        /// <see cref="WriteDraftText(object, string, DraftTextLayout, bool)"/>.
        /// </summary>
        public static (bool Done, string? Error) TakeOutOfDraft(object document, DraftWriteOptions options, out DraftWriteReport report)
        {
            return WriteDraftRegion(document, null, null, DraftTextLayout.LineBreaks, true, options, out report);
        }

        /// <summary>
        /// Why a write into this draft would be refused before it touches anything, or null when it would go ahead: what the
        /// methods above answer then, for a caller that has something to do first that a refusal should also spare.
        /// </summary>
        internal static string? WhyRefused(object document, DraftWriteOptions options)
        {
            object? bookmarks = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;
                return Refusal(document, FindBoundary(document, bookmarks!, true), options, links: true, out _, out _);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex) || ex is IOException || ex is UnauthorizedAccessException)
            {
                return ComObjects.DescribeFailure(ex);
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Why the pane could put no answer in this draft, whatever it says, or null when it could: asked before the AI is, so
        /// that a person does not hear it after the minutes an answer takes. With <paramref name="startsOver"/> the answer is
        /// a new draft in the place of this one.
        /// </summary>
        public static string? WhyNoAnswerGoesIn(object document, bool startsOver) => WhyRefused(
            document, startsOver ? DraftWriteOptions.StartOver(Array.Empty<string>()) : DraftWriteOptions.KeepEverything);

        /// <summary>
        /// Looks into the draft region and says why it cannot be written into; null when it can. <paramref name="look"/> is
        /// what it holds and <paramref name="going"/> the numbers of what the write takes out.
        /// </summary>
        private static string? Refusal(
            object document, DraftBoundary boundary, DraftWriteOptions options, bool links, out DraftLook look, out HashSet<int> going)
        {
            going = new HashSet<int>();
            look = DraftLook.At(document, boundary.RegionEnd, links);
            if (look.Failure != null)
            {
                return LookRefusal(look.Failure, ", so nothing was written");
            }

            if (look.Unplaced > 0)
            {
                return FloatingDrawingRefusal;
            }

            DraftObject? last = look.Objects.Count > 0 ? look.Objects[look.Objects.Count - 1] : null;
            if (last != null && last.End > boundary.RegionEnd)
            {
                return ReachesBelowRefusal;
            }

            going = options.Choose(look.Objects, o => WordRange.RangeText(document, o.Start, o.End), out string? refusal);
            return refusal;
        }

        /// <summary>
        /// One write into the draft region - of <paramref name="text"/>, of <paramref name="html"/>, or of neither, when
        /// something is only taken out. First the draft is looked into, and a write that cannot go ahead ends there, before
        /// anything is touched. Then the text goes in as one undo step (<see cref="OneUndoStep"/>), which is taken back when it
        /// fails or took out what should have stayed.
        /// </summary>
        private static (bool Inserted, string? Error) WriteDraftRegion(
            object document, string? text, string? html, DraftTextLayout layout, bool replaceToEndWhenNoBoundary,
            DraftWriteOptions options, out DraftWriteReport report)
        {
            report = DraftWriteReport.Nothing;
            object? bookmarks = null;
            DraftBoundary? failing = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;
                DraftBoundary boundary = FindBoundary(document, bookmarks!, replaceToEndWhenNoBoundary);
                bool byLine = text != null && layout == DraftTextLayout.Paragraphs;
                string? refusal = Refusal(document, boundary, options, links: byLine, out DraftLook look, out HashSet<int> going);
                if (refusal != null)
                {
                    return (false, refusal);
                }

                string TextOf(DraftObject o) => WordRange.RangeText(document, o.Start, o.End);
                if (byLine && going.Count == 0 && !options.StartsOver
                    && DraftRewrite.Repeats(document, 0, boundary.RegionEnd, text!, look.Objects))
                {
                    // Nothing is touched, not even the signature's marker: there would be an "Undo AI edit" that undoes nothing.
                    report = new DraftWriteReport(
                        look.Objects.Select(o => DraftWriteOptions.TokenOf(o, TextOf, ObjectTokens.ShortNoteLimit)).ToList(),
                        Array.Empty<string>(), 0, Array.Empty<int>(), Array.Empty<string>(), partlyChanged: false)
                    {
                        Unchanged = true,
                    };
                    return (true, null);
                }

                List<string> removed = look.Objects
                    .Where(o => going.Contains(o.Number)).Select(o => DraftWriteOptions.TokenOf(o, TextOf, ObjectTokens.ShortNoteLimit)).ToList();
                DraftWriteReport written = DraftWriteReport.Nothing;
                failing = boundary;
                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, UndoName, () =>
                    written = WriteLookedInto(
                        document, bookmarks!, boundary, look.Objects, going, removed, text, html, layout, options));
                if (outcome.Error == null)
                {
                    failing = null;
                    report = written;
                    return (true, null);
                }

                report = DraftWriteReport.Failed(outcome.PartlyChanged);
                return (false, outcome.Error);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // Only the reads before the write end here: nothing was changed.
                return (false, ComObjects.DescribeFailure(ex));
            }
            finally
            {
                if (failing != null)
                {
                    // The marker went before the write, and the undo brings it back. Where it did not, it goes over what it
                    // marked: a failed write must not leave the signature without its mark.
                    TryRestoreBookmark(document, bookmarks, failing, movedAlong: true);
                }

                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>Why a draft whose table or other object is part of the mail below it as well is not rewritten.</summary>
        internal const string ReachesBelowRefusal =
            "a table or picture of the draft reaches into the signature or the quoted mail below it";

        /// <summary>What Word shows behind "Undo" for an AI edit.</summary>
        private const string UndoName = "AI edit";

        /// <summary>Where the draft region ends and what marks it, as read before a write.</summary>
        private sealed class DraftBoundary
        {
            /// <summary>Whether the region ends where the draft's own signature starts.</summary>
            public bool HasSignature;

            public int Start = -1;

            public int End = -1;

            /// <summary>The end of the document: what stands behind the draft keeps its distance to it, whatever a write did.</summary>
            public int DocumentEnd;

            /// <summary>
            /// A reply or forward with no signature: the text goes into the empty paragraphs above the quoted mail's header
            /// block, and the quoted mail's mark stays on through the write.
            /// </summary>
            public bool AboveQuote;

            /// <summary>The first position that is not the draft's.</summary>
            public int RegionEnd;
        }

        private static DraftBoundary FindBoundary(object document, object bookmarks, bool replaceToEndWhenNoBoundary)
        {
            dynamic bm = (dynamic)bookmarks;
            bm.ShowHidden = true;
            DraftBoundary found = new DraftBoundary { DocumentEnd = WordRange.GetDocumentEnd(document) };
            if (HasItsOwnSignature(bookmarks))
            {
                found.HasSignature = true;
                (found.Start, found.End) = BookmarkSpan(bookmarks, SignatureBookmark);
                found.RegionEnd = found.Start;
            }
            else if ((bool)bm.Exists(OriginalBookmark))
            {
                found.AboveQuote = true;
                found.RegionEnd = BookmarkSpan(bookmarks, OriginalBookmark).Start;
            }
            else if (replaceToEndWhenNoBoundary)
            {
                found.RegionEnd = Math.Max(0, WordRange.GetDocumentEnd(document) - 1);
            }

            return found;
        }

        /// <summary>
        /// The write itself, into a draft that was looked into: <paramref name="objects"/> are what it holds and
        /// <paramref name="going"/> the numbers of those that are to go. It runs inside <see cref="OneUndoStep"/>, which
        /// takes it back when it throws.
        /// </summary>
        private static DraftWriteReport WriteLookedInto(
            object document, object bookmarks, DraftBoundary boundary, IReadOnlyList<DraftObject> objects, HashSet<int> going,
            IReadOnlyList<string> removed, string? text, string? html, DraftTextLayout layout, DraftWriteOptions options)
        {
            dynamic doc = document;
            dynamic bm = (dynamic)bookmarks;
            bool hasSignature = boundary.HasSignature;
            int belowTheDraft = WordRange.GetDocumentEnd(document) - boundary.RegionEnd;
            if (hasSignature)
            {
                object? marker = null;
                try
                {
                    // The marker only; the signature's text stays.
                    marker = bm.Item(SignatureBookmark);
                    ((dynamic)marker!).Delete();
                }
                finally
                {
                    ComObjects.Release(marker);
                }
            }

            // What a person put in the draft and text cannot hold - pictures, Office objects, charts, tables - stays: only
            // the text around it is written (DraftWritePlan). Before the room above the quoted mail is made, because that
            // looks for a paragraph there, and a table can stand in its place.
            bool writes = (text ?? html) != null;
            bool byLine = text != null && layout == DraftTextLayout.Paragraphs;
            bool clears = byLine && options.StartsOver && going.Count == objects.Count;
            int emptyLines = clears && hasSignature ? EmptyLinesAtTheEnd(document, boundary.RegionEnd, objects) : 0;
            List<DraftObject> staying = TakeOut(
                document, objects, going, 0, boundary.RegionEnd, selected: false, links: byLine, out int insertAt, out int shapesRemoved);

            int beforeTheSlot = WordRange.GetDocumentEnd(document);
            if (boundary.AboveQuote && writes)
            {
                // The empty paragraph above the header block stays as the blank line between the text and the quote, so the
                // text ends in one paragraph mark, not two, and an HTML body needs no blank paragraph of its own after it.
                insertAt = byLine && !clears
                    ? QuoteSlot.EndOfDraftAboveQuote(document, insertAt)
                    : QuoteSlot.PrepareSlotAboveQuote(document, insertAt);
            }

            bool madeRoom = WordRange.GetDocumentEnd(document) != beforeTheSlot;
            if (clears)
            {
                // The paragraph the new text then goes in is the old text's own where Word keeps a mail's last one, or where the
                // one above the quoted mail was split off it: a list's or a heading's, as often as not.
                bool isTheOldTexts = boundary.AboveQuote ? madeRoom : !hasSignature && boundary.RegionEnd > 0;
                Clear(document, insertAt - emptyLines);
                insertAt = emptyLines;
                if (isTheOldTexts)
                {
                    GiveTheWrittenTextTheNormalStyle(document, 1, staying);
                }
            }

            if (staying.Count > 0 && staying[staying.Count - 1].End > insertAt)
            {
                throw new DraftWriteException(ReachesBelowRefusal);
            }

            int writtenEnd;
            int newStart = 0;
            int newEnd = 0;
            DraftWritePlan? plan = null;
            bool unchanged = false;
            if (text != null && !byLine && staying.Count == 0 && options.ReadsTokens && ObjectTokens.Any.IsMatch(text))
            {
                // What they stand for has gone from the draft since it was read.
                plan = DraftWritePlan.Create(staying, 0, insertAt, text, '\n', string.Empty);
                text = plan.Gaps[0].Text;
            }

            if (!writes)
            {
                writtenEnd = insertAt;
            }
            else if (byLine)
            {
                int documentEnd = WordRange.GetDocumentEnd(document);
                int oldTextEnd = clears ? 0 : insertAt;
                plan = DraftRewrite.Write(
                    document, 0, oldTextEnd, oldTextEnd, text!, staying, markAtEnd: hasSignature || boundary.AboveQuote,
                    hasSignature ? (from, to) => GiveTheWrittenTextTheNormalStyle(document, to, Array.Empty<DraftObject>()) : (Action<int, int>?)null,
                    out unchanged);
                writtenEnd = insertAt + (WordRange.GetDocumentEnd(document) - documentEnd);
            }
            else if (staying.Count > 0)
            {
                int documentEnd = WordRange.GetDocumentEnd(document);
                plan = WriteAroundObjects(document, text, html, insertAt, hasSignature, staying, out newStart, out newEnd);
                writtenEnd = insertAt + (WordRange.GetDocumentEnd(document) - documentEnd);
            }
            else if (html != null)
            {
                writtenEnd = InsertHtmlIntoDraftRegion(document, html, insertAt, 0, hasSignature);
            }
            else
            {
                string written = text!.Replace("\r\n", "\n").Replace('\n', '\v') + (hasSignature ? "\r\r" : "\r");
                object? range = null;
                try
                {
                    range = doc.Range(0, insertAt);
                    ((dynamic)range!).Text = written;
                    writtenEnd = (int)((dynamic)range).End;
                }
                finally
                {
                    ComObjects.Release(range);
                }
            }

            if (hasSignature)
            {
                // The region moved by what the draft above it grew or shrank.
                int shifted = boundary.End + (writtenEnd - boundary.RegionEnd);
                if (shifted < writtenEnd)
                {
                    shifted = writtenEnd;
                }

                // Word's HTML converter may merge the last inserted paragraph with the signature's first, which leaves the
                // document a character or two shorter than the sum says, and a range past its end is refused.
                int documentEnd = WordRange.GetDocumentEnd(document);
                if (shifted > documentEnd)
                {
                    shifted = documentEnd;
                }

                if (writtenEnd > shifted)
                {
                    writtenEnd = shifted;
                }

                object? restoreRange = null;
                object? restoredMark = null;
                try
                {
                    restoreRange = doc.Range(writtenEnd, shifted);
                    restoredMark = bm.Add(SignatureBookmark, restoreRange);
                }
                finally
                {
                    ComObjects.Release(restoredMark);
                    ComObjects.Release(restoreRange);
                }
            }
            else if (boundary.AboveQuote && writes)
            {
                KeepTheQuotesMark(document, bookmarks, WordRange.GetDocumentEnd(document) - belowTheDraft);
            }

            IReadOnlyList<DraftObject> objectsNow = staying.Count > 0
                ? DraftObjectScan.Find(document, 0, writtenEnd, selected: false, links: byLine)
                : staying;
            if (text != null && layout == DraftTextLayout.LineBreaks && hasSignature)
            {
                // Once the marker is back over the signature.
                GiveTheWrittenTextTheNormalStyle(document, writtenEnd, objectsNow);
            }

            // Counted again, kind by kind, without what came in with the new body: a write that lost one anyway is a
            // failed write, and is taken back.
            List<DraftObject> kept = objectsNow.Where(o => o.End <= newStart || o.Start >= newEnd).ToList();
            IReadOnlyDictionary<DraftObjectKind, int> missing = DraftObject.Missing(staying, kept);
            if (missing.Count > 0)
            {
                throw new DraftWriteException("the rewrite would have taken " + DraftObject.Describe(missing) + " out of the draft");
            }

            return new DraftWriteReport(
                kept.Select(o => DraftWriteOptions.TokenOf(o, k => WordRange.RangeText(document, k.Start, k.End), ObjectTokens.ShortNoteLimit)).ToList(),
                removed,
                shapesRemoved,
                plan?.OutOfOrder ?? Array.Empty<int>(),
                plan?.UnknownTokens ?? Array.Empty<string>(),
                partlyChanged: false)
            {
                Unchanged = unchanged && going.Count == 0 && !options.StartsOver && !madeRoom,
                KeptText = kept.Any(o => o.Kind == DraftObjectKind.Drawing || (o.Kind == DraftObjectKind.Table && HoldsMoreThanText(o)))
                    ? null
                    : string.Join("\n", kept.Where(o => o.Kind == DraftObjectKind.Table).Select(o => WordRange.RangeText(document, o.Start, o.End))),
            };
        }

        /// <summary>
        /// Whether <paramref name="table"/> has something in a cell whose text a stored mail shows and Word does not give, or the
        /// other way round: a text box, an equation.
        /// </summary>
        private static bool HoldsMoreThanText(DraftObject table) =>
            table.Inside.ContainsKey(DraftObjectKind.Drawing) || table.Inside.ContainsKey(DraftObjectKind.Equation);

        /// <summary>Takes <c>[0, end)</c> out for a new draft, which goes into nothing of the old one's.</summary>
        private static void Clear(object document, int end)
        {
            int before = WordRange.GetDocumentEnd(document);
            WordRange.WriteGap(document, new DraftGap(0, end, FormattedText.Empty));
            if (before - WordRange.GetDocumentEnd(document) != end)
            {
                throw new DraftWriteException("Outlook did not take the old draft out");
            }
        }

        /// <summary>
        /// How many positions the empty lines take that stand below the draft's last text or object, above the signature: they
        /// keep the two apart, and stay when a new draft takes the old one's place.
        /// </summary>
        private static int EmptyLinesAtTheEnd(object document, int regionEnd, IReadOnlyList<DraftObject> objects)
        {
            int start = 0;
            int end = regionEnd;
            DraftRewrite.Narrow(document, objects, ref start, ref end, out bool followedByAMark);
            return followedByAMark ? regionEnd - end - 1 : 0;
        }

        /// <summary>
        /// Takes the objects whose numbers are in <paramref name="going"/> out of <c>[start, end)</c>, last first, and returns
        /// the others as they then stand, each under the number it had before, which is the one the new text's tokens have for
        /// it. <paramref name="left"/> is where the region then ends.
        /// </summary>
        internal static List<DraftObject> TakeOut(
            object document, IReadOnlyList<DraftObject> objects, HashSet<int> going, int start, int end, bool selected, bool links,
            out int left, out int shapesRemoved)
        {
            left = end;
            shapesRemoved = 0;
            List<DraftObject> staying = objects.Where(o => !going.Contains(o.Number)).ToList();
            if (going.Count == 0)
            {
                return staying;
            }

            int documentEnd = WordRange.GetDocumentEnd(document);
            foreach (DraftObject gone in objects.Where(o => going.Contains(o.Number)).Reverse())
            {
                shapesRemoved += DraftObjectScan.Delete(document, gone);
            }

            left = end + (WordRange.GetDocumentEnd(document) - documentEnd);
            IReadOnlyList<DraftObject> now = DraftObjectScan.Find(document, start, left, selected, links);
            if (now.Count != staying.Count)
            {
                throw new DraftWriteException("taking an object out of the draft changed the others in it");
            }

            return now.Select((o, i) => o.WithNumber(staying[i].Number)).ToList();
        }

        /// <summary>
        /// Gives the text written at the top of the mail the document's Normal style without direct paragraph formatting, as text
        /// typed in Outlook's compose window has it. Otherwise it keeps the format of the paragraph it was written in front of or
        /// into: above a signature that is the signature's first, "Normal (Web)" as a rule, with 5 pt of space before and after.
        /// <para>
        /// It takes every paragraph that ends at or before <paramref name="writtenEnd"/>, but those that hold one of
        /// <paramref name="objects"/>, which were not written here. Best effort: the text is in the draft, and the write does not
        /// fail over its spacing.
        /// </para>
        /// </summary>
        private static void GiveTheWrittenTextTheNormalStyle(object document, int writtenEnd, IReadOnlyList<DraftObject> objects)
        {
            if (writtenEnd <= 0)
            {
                return;
            }

            dynamic doc = document;
            object? written = null;
            object? paragraphs = null;
            try
            {
                written = doc.Range(0, writtenEnd);
                paragraphs = ((dynamic)written!).Paragraphs;
                int count = (int)((dynamic)paragraphs!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? paragraph = null;
                    object? range = null;
                    try
                    {
                        paragraph = ((dynamic)paragraphs).Item(i);
                        range = ((dynamic)paragraph!).Range;
                        if ((int)((dynamic)range!).End > writtenEnd)
                        {
                            // The signature's first paragraph, which a range ending where it starts still reaches.
                            continue;
                        }

                        int paragraphStart = (int)((dynamic)range).Start;
                        int paragraphEnd = (int)((dynamic)range).End;
                        if (objects.Any(o => o.Start < paragraphEnd && paragraphStart < o.End))
                        {
                            continue;
                        }

                        WordRange.TakeOffItsLook(paragraph!, toNormal: true);
                    }
                    finally
                    {
                        ComObjects.Release(range);
                        ComObjects.Release(paragraph);
                    }
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
            finally
            {
                ComObjects.Release(paragraphs);
                ComObjects.Release(written);
            }
        }

        /// <summary>Why a draft with a floating drawing that has no place in the text is not rewritten (<see cref="DraftLook.Unplaced"/>).</summary>
        internal const string FloatingDrawingRefusal =
            "the draft holds a drawing that floats beside the text, and Outlook does not say where, so a rewrite could remove it. "
            + "Set the drawing to In Line with Text, or take it out, and try again";

        /// <summary>
        /// Writes a body into a draft region that holds objects, without ever writing over or deleting a range one of them
        /// is in. <paramref name="newStart"/> and <paramref name="newEnd"/> bound what an HTML body brought in, which can hold
        /// tables of its own.
        /// </summary>
        private static DraftWritePlan WriteAroundObjects(
            object document, string? text, string? html, int regionEnd, bool hasBoundary, IReadOnlyList<DraftObject> objects,
            out int newStart, out int newEnd)
        {
            string tail = html == null && hasBoundary ? "\r\r" : "\r";
            DraftWritePlan plan = DraftWritePlan.Create(objects, 0, regionEnd, text ?? string.Empty, '\v', tail);
            int room = WordRange.MakeRoomForText(document, ref objects, plan, plan.LacksRoomAbove || (html != null && plan.TextGap == 1));
            if (room > 0)
            {
                plan = DraftWritePlan.Create(objects, 0, regionEnd + room, text ?? string.Empty, '\v', tail);
            }

            // Back to front, so that a stretch not yet written keeps its place. A draft that ends with a table right at the
            // quoted mail has no line below it, and gets none for a text that has nothing there.
            DraftGap last = plan.Gaps[plan.Gaps.Count - 1];
            bool nothingBelow = html == null && !hasBoundary && last.Start == last.End && last.Text == "\r"
                && objects.Count > 0 && objects[objects.Count - 1].Kind == DraftObjectKind.Table;
            for (int i = plan.Gaps.Count - (nothingBelow ? 2 : 1); i >= 0; i--)
            {
                WordRange.WriteGap(document, plan.Gaps[i]);
            }

            newStart = newEnd = 0;
            if (html != null)
            {
                // Something always follows it here, so the converter's last paragraph must not run into it.
                newStart = plan.Gaps[plan.TextGap].Start;
                newEnd = newStart + InsertHtmlIntoDraftRegion(document, html, 0, newStart, hasBoundary: true);
            }

            return plan;
        }

        /// <summary>
        /// Places an already-normalized HTML fragment at <paramref name="insertAt"/>, after taking out <c>[0, draftEnd)</c>, and
        /// returns how much longer the document became by it. That is measured on the document: a collapsed range does not
        /// grow over what is inserted in it.
        /// </summary>
        private static int InsertHtmlIntoDraftRegion(object document, string html, int draftEnd, int insertAt, bool hasBoundary)
        {
            dynamic doc = document;
            string path = WriteTemporaryHtmlFile(html, hasBoundary);
            try
            {
                if (draftEnd > 0)
                {
                    object? clearRange = null;
                    try
                    {
                        clearRange = doc.Range(0, draftEnd);
                        ((dynamic)clearRange!).Delete();
                    }
                    finally
                    {
                        ComObjects.Release(clearRange);
                    }
                }

                int endBefore = WordRange.GetDocumentEnd(document);
                object? insertRange = null;
                try
                {
                    insertRange = doc.Range(insertAt, insertAt);
                    ((dynamic)insertRange!).InsertFile(path, Type.Missing, false, false, false);
                }
                finally
                {
                    ComObjects.Release(insertRange);
                }

                int endAfter = WordRange.GetDocumentEnd(document);
                return Math.Max(0, endAfter - endBefore);
            }
            finally
            {
                try
                {
                    File.Delete(path);
                }
                catch (IOException)
                {
                }
                catch (UnauthorizedAccessException)
                {
                }
            }
        }

        /// <summary>
        /// Writes the fragment as a whole utf-8 .htm file for Word's converter, to be deleted after the insert. When a signature or
        /// another region follows, an empty paragraph goes behind it, so that Word cannot merge the last body paragraph into that.
        /// </summary>
        private static string WriteTemporaryHtmlFile(string html, bool hasBoundary)
        {
            string directory = BodyFolder;
            Directory.CreateDirectory(directory);
            RemoveOldBodies(directory);

            string path = Path.Combine(directory, "draft-body-" + Guid.NewGuid().ToString("N") + ".htm");
            string document = SignatureText.EnsureHtmlDocument(html + (hasBoundary ? "\r\n<p>&nbsp;</p>" : string.Empty));
            File.WriteAllText(path, document, new UTF8Encoding(false));
            return path;
        }

        private static string BodyFolder => Path.Combine(SharedState.Root, "tmp");

        /// <summary>
        /// Deletes the files with the text of a draft that are an hour old or older: a run that was ended while Word took the text
        /// in left them. Best effort. The mail server asks for it as it starts, because nobody may write such a draft again.
        /// </summary>
        public static void RemoveOldBodies()
        {
            RemoveOldBodies(BodyFolder);
        }

        internal static void RemoveOldBodies(string directory)
        {
            try
            {
                DateTime cutoff = DateTime.UtcNow.AddHours(-1);
                foreach (string stale in Directory.GetFiles(directory, "draft-body-*.htm"))
                {
                    if (File.GetLastWriteTimeUtc(stale) < cutoff)
                    {
                        File.Delete(stale);
                    }
                }
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }

    }
}
