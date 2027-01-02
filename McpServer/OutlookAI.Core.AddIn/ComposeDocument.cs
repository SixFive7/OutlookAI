// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>How a plain-text body is laid out in the compose document.</summary>
    public enum DraftTextLayout
    {
        /// <summary>
        /// Every line break is a soft one (a vertical tab) inside one paragraph, with an empty paragraph between the body and a
        /// signature or quote below it: what the MCP server's draft tools write, as the &lt;br&gt; of their HTML fallback.
        /// </summary>
        LineBreaks,

        /// <summary>
        /// Every line its own paragraph, with the format it has in Markdown (<see cref="DraftMarkdown"/>), and only
        /// what differs from the draft written (<see cref="DraftRewrite"/>): what the add-in's task pane writes.
        /// </summary>
        Paragraphs,
    }

    /// <summary>
    /// The regions of an Outlook compose document and the writes into them: the draft itself, the signature, which Outlook
    /// marks with the hidden bookmark <c>_MailAutoSig</c>, and the quoted mail, marked with <c>_MailOriginal</c>. The
    /// add-in's task pane and the MCP server both use it.
    /// <para>
    /// The caller hands over a Word document it holds, on the thread that holds it; nothing here looks for a document, a
    /// window or Outlook itself. <c>Exists()</c> sees a hidden bookmark only while <c>ShowHidden</c> is on, so that goes on
    /// before any is asked for. And Word takes what is put at a bookmark's start into the bookmark: that is why the marks are
    /// taken off or put right around a write.
    /// </para>
    /// </summary>
    public static class ComposeDocument
    {
        /// <summary>The hidden bookmark over the signature region.</summary>
        public const string SignatureBookmark = "_MailAutoSig";

        /// <summary>The hidden bookmark over the quoted original of a reply or forward.</summary>
        public const string OriginalBookmark = "_MailOriginal";

        /// <summary>What a signature write answers when the signature's file is not there.</summary>
        public const string SignatureFileMissing = "SignatureFileMissing";

        /// <summary>What a signature write answers when Word found nothing in the signature's file to put in.</summary>
        public const string SignatureFileEmpty = "InsertFileAddedNothing";

        /// <summary>Word's built-in Normal style (<c>WdBuiltinStyle.wdStyleNormal</c>), whatever its name in the user's language.</summary>
        internal const int WdStyleNormal = -1;

        // ------------------------------------------------------------------ reading the regions

        /// <summary>
        /// Where the draft region ends: the start of its own signature (<see cref="HasItsOwnSignature"/>), else of the quoted
        /// original, else the end of the document.
        /// </summary>
        public static int FindDraftEnd(object document)
        {
            dynamic doc = document;
            object? bookmarks = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;
                bm.ShowHidden = true;
                if (HasItsOwnSignature(bookmarks!))
                {
                    return BookmarkSpan(bookmarks!, SignatureBookmark).Start;
                }

                if ((bool)bm.Exists(OriginalBookmark))
                {
                    return BookmarkSpan(bookmarks!, OriginalBookmark).Start;
                }
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }

            return GetDocumentEnd(document);
        }

        /// <summary>
        /// Whether the draft has a signature of its own. A signature's mark that starts below the start of the quoted mail came
        /// along with that mail and is its sender's, who wrote in Outlook too: it never ends the draft region, and is never
        /// replaced, removed or read as the draft's. One that starts exactly where the quoted mail does is the draft's, as an
        /// older OutlookAI put it there: a sender's never stands there, because the From lines come first.
        /// Asked with the bookmarks' <c>ShowHidden</c> on.
        /// </summary>
        internal static bool HasItsOwnSignature(object bookmarks)
        {
            dynamic bm = (dynamic)bookmarks;
            return (bool)bm.Exists(SignatureBookmark)
                && (!(bool)bm.Exists(OriginalBookmark)
                    || BookmarkSpan(bookmarks, SignatureBookmark).Start <= BookmarkSpan(bookmarks, OriginalBookmark).Start);
        }

        /// <summary>
        /// The draft region's text, without the line breaks around it. Each picture, Office object, chart, drawing and
        /// table in it is its token (<see cref="ObjectTokens"/>), a table's with the text of its cells in it: Word's own
        /// text has a character nobody can read for the first ones and a table's cells as lines of the mail, which a
        /// rewrite would then put beside the table it leaves in place. An <see cref="InvalidOperationException"/>, in words
        /// for the person at the window, when Outlook does not say what the draft holds: a text without the tokens would
        /// make the AI think there is nothing to keep.
        /// </summary>
        public static string ReadDraftText(object document)
        {
            int draftEnd = FindDraftEnd(document);
            DraftLook look = DraftLook.At(document, draftEnd, links: true);
            if (look.Failure != null)
            {
                throw new InvalidOperationException(LookRefusal(look.Failure, string.Empty) + ".");
            }

            return ReadShown(document, 0, draftEnd, look.Objects);
        }

        /// <summary>
        /// <c>[start, end)</c> as the AI reads it, without the line breaks around it: with its format
        /// (<see cref="DraftMarkdown"/>), and as text alone where Word does not say what stands where.
        /// </summary>
        internal static string ReadShown(object document, int start, int end, IReadOnlyList<DraftObject> objects)
        {
            DraftRewrite.Narrow(document, objects, ref start, ref end, out _);
            return DraftRewrite.WithoutEmptyEnds(
                DraftRegion.Read(document, start, end, objects)?.Markdown ?? ReadWithTokens(document, start, end, objects));
        }

        /// <summary>The text of <c>[start, end)</c> with a token for each of <paramref name="objects"/>.</summary>
        internal static string ReadWithTokens(object document, int start, int end, IReadOnlyList<DraftObject> objects)
        {
            StringBuilder text = new StringBuilder();
            int at = start;
            foreach (DraftObject found in objects)
            {
                text.Append(RangeText(document, at, found.Start));
                text.Append(DraftWriteOptions.TokenOf(found, o => RangeText(document, o.Start, o.End), ObjectTokens.WholeNote));
                if (found.Kind == DraftObjectKind.Table)
                {
                    // What follows a table is a paragraph of its own.
                    text.Append('\r');
                }

                at = found.End;
            }

            // A table can run on past the end of the draft, into a signature in one of its cells.
            return at < end ? text.Append(RangeText(document, at, end)).ToString() : text.ToString();
        }

        /// <summary>
        /// Why nothing is done to a draft Outlook gives no view into. <paramref name="consequence"/> comes behind the cause.
        /// </summary>
        internal static string LookRefusal(string failure, string consequence) =>
            "Outlook did not say what pictures and tables the draft holds (" + failure + ")" + consequence + ". Try again in a moment";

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

        /// <summary>
        /// What the draft region holds that a new draft would replace: its text, its pictures and other objects, its
        /// tables. The signature and the quoted mail are not part of it.
        /// </summary>
        public static DraftContent ReadDraftContent(object document)
        {
            dynamic doc = document;
            int draftEnd = FindDraftEnd(document);
            object? range = null;
            try
            {
                range = doc.Range(0, draftEnd);
                dynamic draft = (dynamic)range!;
                return new DraftContent(
                    (string?)draft.Text,
                    CountOf((object)draft.InlineShapes) + DraftObjectScan.EachFloating(document, 0, draftEnd),
                    CountOf((object)draft.Tables));
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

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

        /// <summary>The text of the draft's own signature, or empty when it has none.</summary>
        public static string ReadSignatureText(object document) => ReadBookmarkText(document, SignatureBookmark);

        /// <summary>The quoted original's text, or empty when the draft has none.</summary>
        public static string ReadThreadText(object document) => ReadBookmarkText(document, OriginalBookmark);

        private static string ReadBookmarkText(object document, string name)
        {
            dynamic doc = document;
            object? bookmarks = null;
            object? bookmark = null;
            object? range = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;
                bm.ShowHidden = true;
                if (name == SignatureBookmark ? !HasItsOwnSignature(bookmarks!) : !(bool)bm.Exists(name))
                {
                    return string.Empty;
                }

                bookmark = bm.Item(name);
                range = ((dynamic)bookmark!).Range;
                string text = (string?)((dynamic)range!).Text ?? string.Empty;
                return text.TrimEnd('\r', '\n');
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(bookmark);
                ComObjects.Release(bookmarks);
            }
        }

        internal static (int Start, int End) BookmarkSpan(object bookmarks, string name)
        {
            object? bookmark = null;
            object? range = null;
            try
            {
                bookmark = ((dynamic)bookmarks).Item(name);
                range = ((dynamic)bookmark!).Range;
                return ((int)((dynamic)range!).Start, (int)((dynamic)range).End);
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(bookmark);
            }
        }

        // ------------------------------------------------------------------ the signature region

        /// <summary>
        /// Puts the signature file's content in the place of the draft's signature; when it has none, above the quoted mail, or at
        /// the end of a mail that quotes nothing. The <c>_MailAutoSig</c> bookmark goes over it, so that Outlook and the methods
        /// here know it as the signature. The draft region and the quoted mail are not changed. A missing file inserts nothing.
        /// </summary>
        public static (bool Applied, string? Error) ApplySignature(object document, string signatureFilePath)
        {
            if (string.IsNullOrEmpty(signatureFilePath) || !File.Exists(signatureFilePath))
            {
                return (false, SignatureFileMissing);
            }

            dynamic doc = document;
            object? bookmarks = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;
                bm.ShowHidden = true;

                int insertAt;
                int belowTheQuotesStart = -1;
                if (HasItsOwnSignature(bookmarks!))
                {
                    insertAt = DeleteSignatureRegion(document, bookmarks!);
                }
                else if ((bool)bm.Exists(OriginalBookmark))
                {
                    // A reply or forward made without a window has no signature. It goes into the empty paragraph above the quoted
                    // mail's header block: at the start of _MailOriginal it would take the block's top border, and everything
                    // written above it would stand under that line.
                    int quoteStart = BookmarkSpan(bookmarks!, OriginalBookmark).Start;
                    belowTheQuotesStart = GetDocumentEnd(document) - quoteStart;
                    insertAt = PrepareSlotAboveQuote(document, quoteStart);
                }
                else
                {
                    insertAt = PrepareSlotAtTheEnd(document);
                }

                int endBefore = GetDocumentEnd(document);
                object? insertRange = null;
                try
                {
                    insertRange = doc.Range(insertAt, insertAt);
                    ((dynamic)insertRange!).InsertFile(signatureFilePath, Type.Missing, false, false, false);
                }
                finally
                {
                    ComObjects.Release(insertRange);
                }

                int endAfter = GetDocumentEnd(document);
                int newEnd = insertAt + Math.Max(0, endAfter - endBefore);

                object? newRange = null;
                object? newMark = null;
                try
                {
                    newRange = doc.Range(insertAt, newEnd);

                    // Released here, while the document is still open.
                    newMark = bm.Add(SignatureBookmark, newRange);
                }
                finally
                {
                    ComObjects.Release(newMark);
                    ComObjects.Release(newRange);
                }

                if (belowTheQuotesStart >= 0)
                {
                    KeepTheQuotesMark(document, bookmarks!, endAfter - belowTheQuotesStart);
                }

                return endAfter > endBefore ? (true, null) : (false, SignatureFileEmpty);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return (false, ComObjects.DescribeFailure(ex));
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Puts a signature in as <see cref="ApplySignature"/> does and embeds its pictures, and no others
        /// (<see cref="EmbedLinkedPictures(object)"/>), as one undo step. One that fails halfway is taken back, so that the draft
        /// keeps the signature it had; <paramref name="partlyChanged"/> says when that did not work.
        /// </summary>
        public static (bool Applied, string? Error) ApplySignatureAsOneStep(
            object document, string signatureFilePath, out bool partlyChanged)
        {
            partlyChanged = false;
            if (string.IsNullOrEmpty(signatureFilePath) || !File.Exists(signatureFilePath))
            {
                return (false, SignatureFileMissing);
            }

            object? bookmarks = null;
            DraftBoundary? before = null;
            bool applied = false;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;
                before = FindBoundary(document, bookmarks!, replaceToEndWhenNoBoundary: false);
                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, "AI signature", () =>
                {
                    (bool ok, string? error) = ApplySignature(document, signatureFilePath);
                    if (!ok)
                    {
                        return error ?? "SignatureInsertFailed";
                    }

                    // The rest of the draft is as the person left it, their own linked pictures too.
                    (int start, int end) = BookmarkSpan(bookmarks!, SignatureBookmark);
                    _ = EmbedLinkedPictures(document, start, end);
                    return null;
                });
                applied = outcome.Error == null;
                partlyChanged = outcome.PartlyChanged;
                return (applied, outcome.Error);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return (false, ComObjects.DescribeFailure(ex));
            }
            finally
            {
                if (!applied && before != null)
                {
                    TryRestoreBookmark(document, bookmarks, before, movedAlong: false);
                }

                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Takes the marker and then the signature itself out, and says where it stood. The marker comes back when Word
        /// refuses the second: the signature is still there then, and is one still.
        /// </summary>
        private static int DeleteSignatureRegion(object document, object bookmarks)
        {
            object? mark = null;
            object? range = null;
            int start = -1;
            int end = -1;
            try
            {
                mark = ((dynamic)bookmarks).Item(SignatureBookmark);
                range = ((dynamic)mark!).Range;
                start = (int)((dynamic)range!).Start;
                end = (int)((dynamic)range).End;
                ((dynamic)mark).Delete();
                if (end > start)
                {
                    // Of a range with nothing in it Word deletes the character behind it, which is the quoted mail's.
                    ((dynamic)range).Delete();
                }

                return start;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                TryRestoreBookmark(document, bookmarks, SignatureBookmark, start, end);
                throw;
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(mark);
            }
        }

        /// <summary>
        /// Removes the draft's signature and its mark. Ok with nothing removed when it has none.
        /// </summary>
        public static (bool Ok, bool Removed, string? Error) RemoveSignature(object document)
        {
            dynamic doc = document;
            object? bookmarks = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;
                bm.ShowHidden = true;
                if (!HasItsOwnSignature(bookmarks!))
                {
                    return (true, false, null);
                }

                _ = DeleteSignatureRegion(document, bookmarks!);
                return (true, true, null);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return (false, false, ComObjects.DescribeFailure(ex));
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Stores every linked picture above the quoted mail in the mail itself and returns how many it did. Best effort: a
        /// picture that Word refuses stays linked, and no draft fails over it. Never one in the quoted mail: that is another
        /// person's, and what it links to on the web is not fetched for it. And never an Office object that a person linked to
        /// its workbook, which would follow it no longer.
        /// <para>
        /// Word's <c>Range.InsertFile</c> puts a signature's pictures in as links to the files on this PC. Outlook saves such a
        /// link as it is, so the recipient would get no picture, and when the saved draft is opened and changed again Word writes
        /// an empty frame in the picture's place. A picture that is stored goes along as an attachment.
        /// </para>
        /// </summary>
        public static int EmbedLinkedPictures(object document)
        {
            object? bookmarks = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;
                ((dynamic)bookmarks!).ShowHidden = true;
                return EmbedLinkedPictures(document, 0, (bool)((dynamic)bookmarks!).Exists(OriginalBookmark)
                    ? BookmarkSpan(bookmarks!, OriginalBookmark).Start
                    : GetDocumentEnd(document));
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return 0;
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        private static int EmbedLinkedPictures(object document, int start, int end)
        {
            dynamic doc = document;
            int embedded = 0;
            object? range = null;
            object? shapes = null;
            try
            {
                range = doc.Range(start, end);
                shapes = ((dynamic)range!).InlineShapes;
                dynamic collection = (dynamic)shapes!;
                int count = (int)collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? shape = null;
                    object? link = null;
                    try
                    {
                        shape = collection[i];

                        // wdInlineShapeLinkedPicture, and one that is a line across the page.
                        int type = (int)((dynamic)shape!).Type;
                        if (type != 4 && type != 8)
                        {
                            continue;
                        }

                        link = ((dynamic)shape).LinkFormat;
                        if (link == null)
                        {
                            continue;
                        }

                        // First, or breaking the link leaves no picture behind.
                        ((dynamic)link!).SavePictureWithDocument = true;
                        ((dynamic)link!).BreakLink();
                        embedded++;
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                    {
                    }
                    finally
                    {
                        ComObjects.Release(link);
                        ComObjects.Release(shape);
                    }
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
            finally
            {
                ComObjects.Release(shapes);
                ComObjects.Release(range);
            }

            return embedded;
        }

        // ------------------------------------------------------------------ the draft region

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

            going = options.Choose(look.Objects, o => RangeText(document, o.Start, o.End), out string? refusal);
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

                string TextOf(DraftObject o) => RangeText(document, o.Start, o.End);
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
            /// <summary>The bookmark that starts where the region ends; null when the region has another end.</summary>
            public string? Marker;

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
            DraftBoundary found = new DraftBoundary { DocumentEnd = GetDocumentEnd(document) };
            if (HasItsOwnSignature(bookmarks))
            {
                found.Marker = SignatureBookmark;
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
                found.RegionEnd = Math.Max(0, GetDocumentEnd(document) - 1);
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
            bool hasBoundary = boundary.Marker != null;
            int belowTheDraft = GetDocumentEnd(document) - boundary.RegionEnd;
            if (hasBoundary)
            {
                object? marker = null;
                try
                {
                    // The marker only; the signature's text stays.
                    marker = bm.Item(boundary.Marker);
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
            int emptyLines = clears && hasBoundary ? EmptyLinesAtTheEnd(document, boundary.RegionEnd, objects) : 0;
            List<DraftObject> staying = TakeOut(
                document, objects, going, 0, boundary.RegionEnd, selected: false, links: byLine, out int insertAt, out int shapesRemoved);

            int beforeTheSlot = GetDocumentEnd(document);
            if (boundary.AboveQuote && writes)
            {
                // The empty paragraph above the header block stays as the blank line between the text and the quote, so the
                // text ends in one paragraph mark, not two, and an HTML body needs no blank paragraph of its own after it.
                insertAt = byLine && !clears
                    ? EndOfDraftAboveQuote(document, insertAt)
                    : PrepareSlotAboveQuote(document, insertAt);
            }

            bool madeRoom = GetDocumentEnd(document) != beforeTheSlot;
            if (clears)
            {
                // The paragraph the new text then goes in is the old text's own where Word keeps a mail's last one, or where the
                // one above the quoted mail was split off it: a list's or a heading's, as often as not.
                bool isTheOldTexts = boundary.AboveQuote ? madeRoom : !hasBoundary && boundary.RegionEnd > 0;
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
                int documentEnd = GetDocumentEnd(document);
                int oldTextEnd = clears ? 0 : insertAt;
                plan = DraftRewrite.Write(
                    document, 0, oldTextEnd, oldTextEnd, text!, staying, markAtEnd: hasBoundary || boundary.AboveQuote,
                    hasBoundary ? (from, to) => GiveTheWrittenTextTheNormalStyle(document, to, Array.Empty<DraftObject>()) : (Action<int, int>?)null,
                    out unchanged);
                writtenEnd = insertAt + (GetDocumentEnd(document) - documentEnd);
            }
            else if (staying.Count > 0)
            {
                int documentEnd = GetDocumentEnd(document);
                plan = WriteAroundObjects(document, text, html, insertAt, hasBoundary, staying, out newStart, out newEnd);
                writtenEnd = insertAt + (GetDocumentEnd(document) - documentEnd);
            }
            else if (html != null)
            {
                writtenEnd = InsertHtmlIntoDraftRegion(document, html, insertAt, 0, hasBoundary);
            }
            else
            {
                string written = text!.Replace("\r\n", "\n").Replace('\n', '\v') + (hasBoundary ? "\r\r" : "\r");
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

            if (hasBoundary)
            {
                // The region moved by what the draft above it grew or shrank.
                int shifted = boundary.End + (writtenEnd - boundary.RegionEnd);
                if (shifted < writtenEnd)
                {
                    shifted = writtenEnd;
                }

                // Word's HTML converter may merge the last inserted paragraph with the signature's first, which leaves the
                // document a character or two shorter than the sum says, and a range past its end is refused.
                int documentEnd = GetDocumentEnd(document);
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
                    restoredMark = bm.Add(boundary.Marker, restoreRange);
                }
                finally
                {
                    ComObjects.Release(restoredMark);
                    ComObjects.Release(restoreRange);
                }
            }
            else if (boundary.AboveQuote && writes)
            {
                KeepTheQuotesMark(document, bookmarks, GetDocumentEnd(document) - belowTheDraft);
            }

            IReadOnlyList<DraftObject> objectsNow = staying.Count > 0
                ? DraftObjectScan.Find(document, 0, writtenEnd, selected: false, links: byLine)
                : staying;
            if (text != null && layout == DraftTextLayout.LineBreaks && boundary.Marker == SignatureBookmark)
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
                kept.Select(o => DraftWriteOptions.TokenOf(o, k => RangeText(document, k.Start, k.End), ObjectTokens.ShortNoteLimit)).ToList(),
                removed,
                shapesRemoved,
                plan?.OutOfOrder ?? Array.Empty<int>(),
                plan?.UnknownTokens ?? Array.Empty<string>(),
                partlyChanged: false)
            {
                Unchanged = unchanged && going.Count == 0 && !options.StartsOver && !madeRoom,
                KeptText = kept.Any(o => o.Kind == DraftObjectKind.Drawing || (o.Kind == DraftObjectKind.Table && HoldsMoreThanText(o)))
                    ? null
                    : string.Join("\n", kept.Where(o => o.Kind == DraftObjectKind.Table).Select(o => RangeText(document, o.Start, o.End))),
            };
        }

        /// <summary>
        /// Whether <paramref name="table"/> has something in a cell whose text a stored mail shows and Word does not give, or the
        /// other way round: a text box, an equation.
        /// </summary>
        private static bool HoldsMoreThanText(DraftObject table) =>
            table.Inside.ContainsKey(DraftObjectKind.Drawing) || table.Inside.ContainsKey(DraftObjectKind.Equation);

        /// <summary>
        /// Has the quoted mail's mark start at the quoted mail, at <paramref name="start"/>. Word takes what is put at a
        /// bookmark's start into it, and where nothing stands above the quoted mail the text goes exactly there: it would be read
        /// as a part of that mail, and the draft as empty.
        /// </summary>
        private static void KeepTheQuotesMark(object document, object bookmarks, int start)
        {
            (int marked, int end) = BookmarkSpan(bookmarks, OriginalBookmark);
            if (marked == start)
            {
                return;
            }

            object? quote = null;
            object? mark = null;
            try
            {
                quote = ((dynamic)document).Range(start, end);
                mark = ((dynamic)bookmarks).Add(OriginalBookmark, quote);
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(quote);
            }
        }

        /// <summary>Takes <c>[0, end)</c> out for a new draft, which goes into nothing of the old one's.</summary>
        private static void Clear(object document, int end)
        {
            int before = GetDocumentEnd(document);
            WriteGap(document, new DraftGap(0, end, FormattedText.Empty));
            if (before - GetDocumentEnd(document) != end)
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

            int documentEnd = GetDocumentEnd(document);
            foreach (DraftObject gone in objects.Where(o => going.Contains(o.Number)).Reverse())
            {
                shapesRemoved += DraftObjectScan.Delete(document, gone);
            }

            left = end + (GetDocumentEnd(document) - documentEnd);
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

                        TakeOffItsLook(paragraph!, toNormal: true);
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

        /// <summary>
        /// Takes off a paragraph what was set on it alone, and <paramref name="toNormal"/> gives it the Normal style. That it runs from
        /// right to left and stands at that side stays: Hebrew or Arabic text has it from the paragraph it was written in, and is not
        /// read well without.
        /// </summary>
        private static void TakeOffItsLook(object paragraph, bool toNormal)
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
            int room = MakeRoomForText(document, ref objects, plan, plan.LacksRoomAbove || (html != null && plan.TextGap == 1));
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
                WriteGap(document, plan.Gaps[i]);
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

        /// <summary>Whether a paragraph ends at <paramref name="position"/>, one that is hidden too.</summary>
        internal static bool IsParagraphMark(object document, int position) =>
            RangeText(document, position, position + 1) is var shown
                && (shown == "\r" || (shown.Length == 0 && DraftRegion.TextWithCodes(document, position, position + 1) == "\r"));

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

                int endBefore = GetDocumentEnd(document);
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

                int endAfter = GetDocumentEnd(document);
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
        /// Where a signature goes in a mail that has none and quotes nothing: in an empty paragraph at the end, below the text or
        /// below another empty paragraph. In the only paragraph of an empty mail the signature would start where a person types
        /// next, Word would take the whole mail into the signature's mark, and the next signature would replace it. Text that ends
        /// the mail without a line under it gets one, so that the signature does not go on in its last line.
        /// </summary>
        private static int PrepareSlotAtTheEnd(object document)
        {
            int end = Math.Max(0, GetDocumentEnd(document) - 1);
            (int lastStart, string? last) = ParagraphAt(document, end);
            if (lastStart > 0 && QuoteSlotRules.IsBlankParagraphText(last))
            {
                return end;
            }

            InsertParagraphMark(document, end);
            return end + 1;
        }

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
        /// (<see cref="KeepTheQuotesMark"/>).
        /// </summary>
        private static int PrepareSlotAboveQuote(object document, int originalStart)
        {
            originalStart = GiveTheQuoteItsOwnParagraph(document, originalStart);
            int headerStart = ParagraphStartAt(document, originalStart);
            (int lastStart, string? last) = headerStart > 0 ? ParagraphAt(document, headerStart - 1) : (0, null);

            switch (QuoteSlotRules.Decide(headerStart, last))
            {
                case QuoteSlotAction.UseLastParagraph:
                    return lastStart;

                case QuoteSlotAction.SplitLastParagraph:
                    // Before the paragraph's own mark: its text keeps its paragraph, and an empty one is left above the block.
                    InsertParagraphMark(document, headerStart - 1);
                    return headerStart;

                default:
                    InsertParagraphMark(document, headerStart);
                    TakeOffTheBlocksLook(document, headerStart);
                    return headerStart;
            }
        }

        /// <summary>
        /// Text a person has in the header block's own paragraph, having taken out the line between the two, becomes a paragraph
        /// of its own above the block. Otherwise it would not count as the draft's, and an edit would write its text above it once
        /// more. Returns where the quoted mail starts then.
        /// </summary>
        private static int GiveTheQuoteItsOwnParagraph(object document, int originalStart)
        {
            int start = ParagraphStartAt(document, originalStart);
            if (start == originalStart || QuoteSlotRules.IsBlankParagraphText(RangeText(document, start, originalStart)))
            {
                return originalStart;
            }

            InsertParagraphMark(document, originalStart);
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
                TakeOffItsLook(paragraph!, toNormal: false);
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

        /// <summary>
        /// The same for a text of which only what differs from the draft is written: what a person typed in the paragraph right
        /// above the header block stays in it, and no empty one is put below it at every edit.
        /// </summary>
        private static int EndOfDraftAboveQuote(object document, int originalStart)
        {
            originalStart = GiveTheQuoteItsOwnParagraph(document, originalStart);
            int headerStart = ParagraphStartAt(document, originalStart);
            bool endsRightAboveIt = headerStart > 0 && headerStart == originalStart
                && QuoteSlotRules.Decide(headerStart, ParagraphAt(document, headerStart - 1).Text) == QuoteSlotAction.SplitLastParagraph;
            return endsRightAboveIt ? headerStart : PrepareSlotAboveQuote(document, originalStart);
        }

        private static void InsertParagraphMark(object document, int position)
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

        /// <summary>The start of the paragraph that holds document position <paramref name="position"/>.</summary>
        private static int ParagraphStartAt(object document, int position) => ParagraphAt(document, position).Start;

        /// <summary>The paragraph that holds document position <paramref name="position"/>: its start, and its text, null when Word does not give it.</summary>
        private static (int Start, string? Text) ParagraphAt(object document, int position)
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

        /// <summary>
        /// Writes the fragment as a whole utf-8 .htm file for Word's converter, to be deleted after the insert. When a signature or
        /// another region follows, an empty paragraph goes behind it, so that Word cannot merge the last body paragraph into that.
        /// </summary>
        private static string WriteTemporaryHtmlFile(string html, bool hasBoundary)
        {
            string directory = Path.Combine(SharedState.Root, "tmp");
            Directory.CreateDirectory(directory);
            PurgeStaleTemporaryFiles(directory);

            string path = Path.Combine(directory, "draft-body-" + Guid.NewGuid().ToString("N") + ".htm");
            string document = SignatureText.EnsureHtmlDocument(html + (hasBoundary ? "\r\n<p>&nbsp;</p>" : string.Empty));
            File.WriteAllText(path, document, new UTF8Encoding(false));
            return path;
        }

        /// <summary>Best-effort cleanup of temp bodies a crashed run could have left behind.</summary>
        private static void PurgeStaleTemporaryFiles(string directory)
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

        /// <summary>
        /// Puts the marker of <paramref name="boundary"/> back when it is gone, over what it marked. That ends where it did,
        /// counted from the document's end, and starts either there too (<paramref name="movedAlong"/>: only the draft above it
        /// was written) or where it did, counted from the start (it was itself replaced). Best effort.
        /// </summary>
        private static void TryRestoreBookmark(object document, object? bookmarksObject, DraftBoundary boundary, bool movedAlong)
        {
            if (bookmarksObject == null || boundary.Marker == null)
            {
                return;
            }

            int moved;
            try
            {
                moved = GetDocumentEnd(document) - boundary.DocumentEnd;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return;
            }

            int start = Math.Max(0, boundary.Start + (movedAlong ? moved : 0));
            TryRestoreBookmark(document, bookmarksObject, boundary.Marker, start, Math.Max(start, boundary.End + moved));
        }

        /// <summary>Puts a marker back over what it marked, when it is gone. Best effort.</summary>
        private static void TryRestoreBookmark(object document, object bookmarksObject, string name, int start, int end)
        {
            if (start < 0 || end < start)
            {
                return;
            }

            object? range = null;
            object? restored = null;
            try
            {
                dynamic bm = (dynamic)bookmarksObject;
                if ((bool)bm.Exists(name))
                {
                    return;
                }

                range = ((dynamic)document).Range(start, end);
                restored = bm.Add(name, range);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
            finally
            {
                ComObjects.Release(restored);
                ComObjects.Release(range);
            }
        }

        /// <summary>The end of the document's content.</summary>
        public static int GetDocumentEnd(object document)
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
    }
}
