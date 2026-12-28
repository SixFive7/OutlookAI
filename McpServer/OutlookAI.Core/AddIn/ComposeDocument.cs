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
        /// Every line break a soft line break (vertical tab) inside one paragraph, and an empty
        /// paragraph between the body and a signature or quote below it: what the MCP server's draft
        /// tools write, matching the &lt;br&gt; of their HTML fallback.
        /// </summary>
        LineBreaks,

        /// <summary>
        /// Every line its own paragraph, with the format it has in Markdown (<see cref="DraftMarkdown"/>), and only
        /// what differs from the draft written (<see cref="DraftEdit"/>): what the add-in's task pane writes.
        /// </summary>
        Paragraphs,
    }

    /// <summary>
    /// The regions of an Outlook compose document and the writes into them, on an already-acquired
    /// Word document: the draft the user or the agent writes, the signature region Outlook marks with
    /// the hidden bookmark <c>_MailAutoSig</c>, and the quoted original it marks with
    /// <c>_MailOriginal</c>. The one copy the add-in's task pane and the MCP server both use (the
    /// code-sharing refactor's stage S4, survey groups A02 to A04); until then the server kept a port
    /// of the pane's technique to late-bound COM, which had since gained fixes the pane lacked.
    /// <para>
    /// Every member takes the document as an object and works late-bound, and nothing here finds a
    /// document, an inspector or Outlook itself: the caller hands over a document it holds, on the
    /// thread that holds it. The HTML write puts a temporary .htm file under the user's
    /// <c>%LOCALAPPDATA%\OutlookAI\tmp</c> for Word's converter and deletes it at once.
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

        /// <summary>Word's built-in Normal style (<c>WdBuiltinStyle.wdStyleNormal</c>), whatever its name in the user's language.</summary>
        internal const int WdStyleNormal = -1;

        // ------------------------------------------------------------------ reading the regions

        /// <summary>
        /// Where the draft region ends: the start of the signature region, else of the quoted original,
        /// else the end of the document.
        /// </summary>
        public static int FindDraftEnd(object document)
        {
            dynamic doc = document;
            object? bookmarks = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;

                // Both markers are HIDDEN bookmarks - invisible to Exists() unless ShowHidden is on.
                bm.ShowHidden = true;
                foreach (string name in new[] { SignatureBookmark, OriginalBookmark })
                {
                    if ((bool)bm.Exists(name))
                    {
                        return BookmarkSpan(bookmarks!, name).Start;
                    }
                }
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }

            return GetDocumentEnd(document);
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
            DraftLook look = DraftLook.At(document, draftEnd);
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
            DraftEdit.Narrow(document, objects, ref start, ref end, out _);
            return DraftRegion.Read(document, start, end, objects)?.Markdown.Trim('\n')
                ?? ReadWithTokens(document, start, end, objects).Trim('\r', '\n');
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

        /// <summary>The signature region's text, or empty when the draft has none.</summary>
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
                if (!(bool)bm.Exists(name))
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

        private static (int Start, int End) BookmarkSpan(object bookmarks, string name)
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
        /// The bookmark dance itself: replace the <c>_MailAutoSig</c> region (or insert above
        /// <c>_MailOriginal</c>, or at the end of the document when neither exists) with the
        /// signature file's content, and recreate the <c>_MailAutoSig</c> bookmark over it, so that
        /// Outlook and the draft/signature/thread split keep working on this draft. The draft region and
        /// the quoted thread are never modified. A missing file inserts nothing.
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

                // _MailAutoSig/_MailOriginal are HIDDEN bookmarks - invisible to
                // Exists() unless ShowHidden is on.
                bm.ShowHidden = true;

                int insertAt;
                if ((bool)bm.Exists(SignatureBookmark))
                {
                    // Replace: drop the marker, then the signature content itself.
                    object? sigBookmark = null;
                    object? sigRange = null;
                    try
                    {
                        sigBookmark = bm.Item(SignatureBookmark);
                        sigRange = ((dynamic)sigBookmark!).Range;
                        insertAt = (int)((dynamic)sigRange!).Start;
                        ((dynamic)sigBookmark).Delete();
                        ((dynamic)sigRange).Delete();
                    }
                    finally
                    {
                        ComObjects.Release(sigRange);
                        ComObjects.Release(sigBookmark);
                    }
                }
                else if ((bool)bm.Exists(OriginalBookmark))
                {
                    // No signature yet - a reply or forward made without an inspector never has one: it goes into
                    // the empty paragraph directly above the quoted message's header block, NOT at _MailOriginal's
                    // start, which sits inside that block's bordered first paragraph. There it took the block's top
                    // border and, with the body written above it, put the agent's whole text under the separator line
                    // (Q149, 12 of 12 measured replies and forwards; Q209 (a), decided 2026-11-18).
                    insertAt = PrepareSlotAboveQuote(document, BookmarkSpan(bookmarks!, OriginalBookmark).Start);
                }
                else
                {
                    // Plain new draft: end of document (before the final paragraph mark).
                    insertAt = Math.Max(0, GetDocumentEnd(document) - 1);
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

                // Recreate the marker over the inserted content so Outlook (and the
                // draft/signature/quote split) keep working on this draft.
                object? newRange = null;
                object? newMark = null;
                try
                {
                    newRange = doc.Range(insertAt, newEnd);

                    // Bookmarks.Add hands back the Bookmark it made: released here, while the
                    // document is still open, never by the garbage collector after it closed.
                    newMark = bm.Add(SignatureBookmark, newRange);
                }
                finally
                {
                    ComObjects.Release(newMark);
                    ComObjects.Release(newRange);
                }

                return endAfter > endBefore ? (true, null) : (false, "InsertFileAddedNothing");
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
        /// Puts a signature in as <see cref="ApplySignature"/> does and embeds its pictures
        /// (<see cref="EmbedLinkedPictures"/>), as one undo step. One that fails halfway is taken back, so that the draft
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
                        throw new DraftWriteException(error ?? "SignatureInsertFailed");
                    }

                    _ = EmbedLinkedPictures(document);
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
                    TryRestoreBookmark(bookmarks, before.Marker, before.Start, before.End);
                }

                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Removes the signature region - the <c>_MailAutoSig</c> bookmark and its content. Ok with
        /// nothing removed when the draft has no such region.
        /// </summary>
        public static (bool Ok, bool Removed, string? Error) RemoveSignature(object document)
        {
            dynamic doc = document;
            object? bookmarks = null;
            object? sigBookmark = null;
            object? sigRange = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;

                // _MailAutoSig is a HIDDEN bookmark - invisible to Exists() unless ShowHidden is on.
                bm.ShowHidden = true;
                if (!(bool)bm.Exists(SignatureBookmark))
                {
                    return (true, false, null);
                }

                sigBookmark = bm.Item(SignatureBookmark);
                sigRange = ((dynamic)sigBookmark!).Range;
                ((dynamic)sigBookmark).Delete();
                ((dynamic)sigRange!).Delete();
                return (true, true, null);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return (false, false, ComObjects.DescribeFailure(ex));
            }
            finally
            {
                ComObjects.Release(sigRange);
                ComObjects.Release(sigBookmark);
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Turns every LINKED picture in the compose document into an EMBEDDED one, and
        /// returns how many it converted. Best-effort by design: a failure here must never
        /// fail a composition, so every COM problem is swallowed and simply not counted.
        /// <para>
        /// ⚠ THE MECHANISM THIS EXISTS FOR (live-measured, D47). Word's
        /// <c>Range.InsertFile</c> of a signature .htm does NOT embed the signature's
        /// images: it inserts each one as a LINKED <c>InlineShape</c> pointing at the file
        /// on disk, and Outlook stores that link verbatim, so the saved draft carries
        /// <c>&lt;img src="file:///…\Signatures\&lt;name&gt;_files\logo.png"&gt;</c> and
        /// ZERO attachments. The link only renders because the file happens to sit on this
        /// machine. Re-rendering such a document - which is exactly what
        /// <c>update_draft</c> does when the held inspector re-materializes the saved HTML
        /// - makes Word re-serialize the unresolved linked picture as its VML placeholder
        /// AutoShape (<c>&lt;v:rect … alt="logo"&gt;</c>), and the <c>&lt;img&gt;</c>
        /// disappears. Embedding the picture at composition time removes the link, so
        /// Outlook writes real image bytes as an inline <c>cid:</c> attachment that
        /// survives any number of re-renders - and reaches the recipient, which a
        /// <c>file:///</c> link never could.
        /// </para>
        /// <c>SavePictureWithDocument</c> must be set BEFORE <c>BreakLink</c>: breaking a
        /// link whose picture is not stored with the document leaves nothing behind.
        /// </summary>
        public static int EmbedLinkedPictures(object document)
        {
            dynamic doc = document;
            int embedded = 0;
            object? shapes = null;
            try
            {
                shapes = doc.InlineShapes;
                dynamic collection = (dynamic)shapes!;
                int count = (int)collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? shape = null;
                    object? link = null;
                    try
                    {
                        shape = collection[i];

                        // An already-embedded picture has no LinkFormat: late-bound COM
                        // answers either null or a binding failure, and both mean skip.
                        link = ((dynamic)shape!).LinkFormat;
                        if (link == null)
                        {
                            continue;
                        }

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
            }

            return embedded;
        }

        // ------------------------------------------------------------------ the draft region

        /// <summary>
        /// Writes a plain-text body into the DRAFT region, laid out as <paramref name="layout"/> says.
        /// <para>
        /// The draft region ends where the signature (<c>_MailAutoSig</c>) or, absent that, the quoted
        /// original (<c>_MailOriginal</c>) begins. The boundary marker is DELETED before the write and
        /// RECREATED over the (shifted, byte-identical) region afterwards. That dance is load-bearing,
        /// not cosmetic: Word absorbs text inserted at a bookmark's start INTO that bookmark, so writing
        /// straight to Range(0,0) while <c>_MailAutoSig</c> starts at 0 made the agent body part of the
        /// signature region (the A1 defect - live-proven on an account without a default signature).
        /// Recreating the marker keeps Outlook's signature handling and the draft/signature/thread split
        /// working on the draft. The signature and quote regions themselves are never modified.
        /// </para>
        /// <para>
        /// ⚠ WITH NO BOUNDARY MARKER the draft region has no upper bound, and callers need OPPOSITE
        /// things (live-caught by the batch-C reply test): on a CREATE the document holds only empty
        /// boilerplate, so writing at 0 is correct and safe; on an UPDATE - and in the task pane, which
        /// rewrites what the user wrote - the document holds the PREVIOUS body, so writing at 0 would
        /// PREPEND. <paramref name="replaceToEndWhenNoBoundary"/> makes the draft region run to the end
        /// of the document then (minus Word's final paragraph mark, which cannot be deleted).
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
        /// Writes an already-normalized HTML body into the DRAFT region: the region is CLEARED and the
        /// markup is inserted with <c>Range.InsertFile</c> from a temporary .htm file - the same verb
        /// <see cref="ApplySignature"/> uses, and the only rich-content mechanism proven in this
        /// codebase. Word's own HTML converter does the rendering, so headings, lists and tables arrive
        /// as real Word structures inside the message's WordSection1, and the boundary marker is
        /// re-anchored by the SAME <c>Content.End</c> delta arithmetic - a collapsed insert range does
        /// not span what was inserted, so the length must be measured, not read off the range.
        /// Otherwise as <see cref="WriteDraftText"/>.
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
        /// <paramref name="newText"/> says whether the write brings a new body.
        /// </summary>
        internal static string? WhyRefused(object document, bool newText, DraftWriteOptions options)
        {
            object? bookmarks = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;
                return Refusal(document, FindBoundary(document, bookmarks!, true), newText, options, out _, out _);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return ComObjects.DescribeFailure(ex);
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// Looks into the draft region and says why it cannot be written into; null when it can. <paramref name="look"/> is
        /// what it holds and <paramref name="going"/> the numbers of what the write takes out.
        /// </summary>
        private static string? Refusal(
            object document, DraftBoundary boundary, bool newText, DraftWriteOptions options, out DraftLook look,
            out HashSet<int> going)
        {
            going = new HashSet<int>();
            look = DraftLook.At(document, boundary.RegionEnd);
            if (look.Failure != null)
            {
                return LookRefusal(look.Failure, ", so nothing was written");
            }

            if (look.Floating > 0)
            {
                return FloatingDrawingRefusal;
            }

            DraftObject? last = look.Objects.Count > 0 ? look.Objects[look.Objects.Count - 1] : null;
            if (last != null && last.End > boundary.RegionEnd)
            {
                return ReachesBelowRefusal;
            }

            if (boundary.AboveQuote && newText && last?.Kind == DraftObjectKind.Table
                && last.End >= ParagraphStartAt(document, boundary.RegionEnd))
            {
                // Nothing can be written between the two without writing into one of them.
                return TableAtQuoteRefusal;
            }

            going = options.Choose(look.Objects, o => RangeText(document, o.Start, o.End), out string? refusal);
            return refusal;
        }

        /// <summary>
        /// One write into the draft region - of <paramref name="text"/>, of <paramref name="html"/>, or of neither, when
        /// something is only taken out - in three parts. First the draft is looked into, and a write that cannot go
        /// ahead ends there, before anything is touched. Then the text goes in as one undo step
        /// (<see cref="OneUndoStep"/>). And a write that fails, or that took out what should have stayed, is taken back.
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
                string? refusal = Refusal(
                    document, boundary, (text ?? html) != null, options, out DraftLook look, out HashSet<int> going);
                if (refusal != null)
                {
                    return (false, refusal);
                }

                string TextOf(DraftObject o) => RangeText(document, o.Start, o.End);
                if (text != null && layout == DraftTextLayout.Paragraphs && going.Count == 0
                    && DraftEdit.Repeats(document, 0, boundary.RegionEnd, text, look.Objects))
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
                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, UndoName, formatted =>
                    written = WriteLookedInto(
                        document, bookmarks!, boundary, look.Objects, going, removed, text, html, layout, options.ReadsTokens, formatted));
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
                    // The marker went before the write, and the undo brings it back; where it did not, it goes over the
                    // ORIGINAL range, so that a failed write cannot silently strip the signature/quote anchor.
                    TryRestoreBookmark(bookmarks, failing.Marker, failing.Start, failing.End);
                }

                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>Why a draft whose last table ends where the quoted mail begins is not rewritten.</summary>
        internal const string TableAtQuoteRefusal =
            "the table at the end of the draft touches the quoted mail below it. Put an empty line between them, and try again";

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

            /// <summary>
            /// A reply or forward with no signature (Q209 (a)): the text goes into the empty paragraphs above the quoted
            /// message's header block. _MailOriginal itself is never touched: nothing is written at its start, so Word has
            /// nothing to absorb into it.
            /// </summary>
            public bool AboveQuote;

            /// <summary>The first position that is not the draft's.</summary>
            public int RegionEnd;
        }

        private static DraftBoundary FindBoundary(object document, object bookmarks, bool replaceToEndWhenNoBoundary)
        {
            dynamic bm = (dynamic)bookmarks;

            // _MailAutoSig/_MailOriginal are HIDDEN bookmarks - invisible to
            // Exists() unless ShowHidden is on.
            bm.ShowHidden = true;
            DraftBoundary found = new DraftBoundary();
            if ((bool)bm.Exists(SignatureBookmark))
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
            IReadOnlyList<string> removed, string? text, string? html, DraftTextLayout layout, bool readsTokens, Action formatted)
        {
            dynamic doc = document;
            dynamic bm = (dynamic)bookmarks;
            bool hasBoundary = boundary.Marker != null;
            if (hasBoundary)
            {
                object? marker = null;
                try
                {
                    // Marker only - the signature/quote CONTENT stays untouched.
                    marker = bm.Item(boundary.Marker);
                    ((dynamic)marker!).Delete();
                    formatted();
                }
                finally
                {
                    ComObjects.Release(marker);
                }
            }

            // The DRAFT region [0, boundary) is REPLACED, so the body starts at the top instead of
            // below a template's blank paragraphs.
            int regionEnd = boundary.RegionEnd;
            bool writes = (text ?? html) != null;
            bool byLine = text != null && layout == DraftTextLayout.Paragraphs;
            if (boundary.AboveQuote && writes)
            {
                // The draft region runs to the empty paragraph kept above the header block, which stays as the
                // blank line between the text and the quote - so the text ends in one paragraph mark, not two,
                // and an HTML body needs no blank paragraph of its own after it.
                regionEnd = byLine
                    ? EndOfDraftAboveQuote(document, boundary.RegionEnd)
                    : PrepareSlotAboveQuote(document, boundary.RegionEnd);
            }

            // What a person put in the draft and text cannot hold - pictures, Office objects, charts, tables - stays: only
            // the text around it is written (DraftWritePlan). A draft without any takes the way it always took.
            List<DraftObject> staying = TakeOut(
                document, objects, going, 0, regionEnd, selected: false, out int insertAt, out int shapesRemoved);

            if (staying.Count > 0 && staying[staying.Count - 1].End > insertAt)
            {
                throw new DraftWriteException(ReachesBelowRefusal);
            }

            int writtenEnd;
            int newStart = 0;
            int newEnd = 0;
            DraftWritePlan? plan = null;
            bool unchanged = false;
            if (text != null && !byLine && staying.Count == 0 && readsTokens && ObjectTokens.Any.IsMatch(text))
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
                plan = DraftEdit.Write(
                    document, 0, insertAt, insertAt, text!, staying, markAtEnd: hasBoundary || boundary.AboveQuote,
                    hasBoundary ? (from, to) => GiveTheWrittenTextTheNormalStyle(document, to, Array.Empty<DraftObject>()) : (Action<int, int>?)null,
                    formatted, out unchanged);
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
                // The region moved by (new draft length - old draft length).
                int shifted = boundary.End + (writtenEnd - regionEnd);
                if (shifted < writtenEnd)
                {
                    shifted = writtenEnd;
                }

                // Word's HTML converter may merge the last inserted paragraph with the
                // signature's first, leaving the document a character or two shorter
                // than the arithmetic predicts. An out-of-range Range() would throw and
                // silently demote the whole composition to the HTML fallback, so clamp.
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
                    formatted();
                }
                finally
                {
                    ComObjects.Release(restoredMark);
                    ComObjects.Release(restoreRange);
                }
            }

            IReadOnlyList<DraftObject> objectsNow = staying.Count > 0
                ? DraftObjectScan.Find(document, 0, writtenEnd, selected: false)
                : staying;
            if (text != null && layout == DraftTextLayout.LineBreaks && boundary.Marker == SignatureBookmark)
            {
                // Q222 (a): text written above a signature took the signature's first paragraph's format. Only once
                // the marker is back over the signature, and never failing the write it follows.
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
                Unchanged = unchanged && going.Count == 0,
            };
        }

        /// <summary>
        /// Takes the objects whose numbers are in <paramref name="going"/> out of <c>[start, end)</c>, last first, and returns
        /// the others as they then stand, each under the number it had before, which is the one the new text's tokens have for
        /// it. <paramref name="left"/> is where the region then ends.
        /// </summary>
        internal static List<DraftObject> TakeOut(
            object document, IReadOnlyList<DraftObject> objects, HashSet<int> going, int start, int end, bool selected,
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
            IReadOnlyList<DraftObject> now = DraftObjectScan.Find(document, start, left, selected);
            if (now.Count != staying.Count)
            {
                throw new DraftWriteException("taking an object out of the draft changed the others in it");
            }

            return now.Select((o, i) => o.WithNumber(staying[i].Number)).ToList();
        }

        /// <summary>
        /// Q222 (a), decided on the maintainer's behalf on 2026-11-30: text written above a signature takes the document's
        /// Normal style, as text a person types into Outlook's compose window does - Word's Normal, no space before or after
        /// (Q211 (b), measured 2026-11-18: 6 of 6 typed trials). Written into the region before the signature, the new
        /// paragraphs took the format of the signature's first paragraph, "Normal (Web)" with 5 pt before and after, and
        /// so did the blank line under them (6 of 6 of the product's drafts with a signature).
        /// <para>
        /// Every paragraph that ends at or before <paramref name="writtenEnd"/> - the text and the blank line, never the
        /// signature, which starts there - gets the Normal style and loses the direct paragraph formatting it took along.
        /// Nothing here sets a font: measured 2026-12-15 above a signature whose first line is Courier New 9 pt red, the
        /// text came out in the Normal style's Aptos 12 pt, automatic colour, and the signature kept its own (1 of 1;
        /// whether Word never gave the text the signature's font or the style took it away again is not known). A failure
        /// leaves the text as written, in the spacing it had: the write itself has already succeeded, and a draft must not
        /// drop to the HTML fallback over its spacing. A paragraph that holds one of <paramref name="objects"/> is not
        /// text written here, and keeps its format.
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

                        ((dynamic)paragraph).Style = WdStyleNormal;
                        ((dynamic)paragraph).Reset();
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
                // Best effort, as the summary says: the text is in the draft.
            }
            finally
            {
                ComObjects.Release(paragraphs);
                ComObjects.Release(written);
            }
        }

        /// <summary>Why a draft with a floating drawing is not rewritten.</summary>
        internal const string FloatingDrawingRefusal =
            "the draft holds a drawing that floats beside the text, and a rewrite could remove it. "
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
            if ((plan.LacksRoomAbove || (html != null && plan.TextGap == 1)) && MakeRoomAbove(document, ref objects))
            {
                plan = DraftWritePlan.Create(objects, 0, regionEnd + 1, text ?? string.Empty, '\v', tail);
            }

            // Back to front, so that a stretch not yet written keeps its place.
            for (int i = plan.Gaps.Count - 1; i >= 0; i--)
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
        /// Puts an empty paragraph above the first of <paramref name="objects"/>, a table nothing stands above, where a
        /// position before the table would be in its first cell: splitting a table before its first row does that. False when
        /// Word would not, and the text then goes below the table, which the write reports
        /// (<see cref="DraftWritePlan.OutOfOrder"/>).
        /// </summary>
        internal static bool MakeRoomAbove(object document, ref IReadOnlyList<DraftObject> objects)
        {
            int at = objects[0].Start;
            int end = GetDocumentEnd(document);
            object? range = null;
            object? tables = null;
            object? table = null;
            object? parted = null;
            try
            {
                range = ((dynamic)document).Range(at, objects[0].End);
                tables = ((dynamic)range!).Tables;
                table = ((dynamic)tables!)[1];
                parted = ((dynamic)table!).Split(1);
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
                throw new DraftWriteException("Outlook could not make room above the table at the top");
            }

            objects = objects.Select(o => o.MovedBy(1)).ToList();
            return true;
        }

        /// <summary>
        /// Gives one stretch between objects its new text. A paragraph mark it had at either end and is to have again is
        /// left alone: the last one belongs to what follows, and a table or a signature below must not lose it.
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

            dynamic doc = document;
            object? range = null;
            try
            {
                range = doc.Range(start, end);
                ((dynamic)range!).Text = text;
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        internal static bool IsParagraphMark(object document, int position) => RangeText(document, position, position + 1) == "\r";

        /// <summary>
        /// Places an already-normalized HTML fragment into the draft region and returns the document
        /// length of what came in: with <paramref name="insertAt"/> 0, the offset just PAST it, which is where the
        /// signature/quote region now begins.
        /// <para>
        /// Mechanism: clear the compose boilerplate <c>[0, draftEnd)</c>, then
        /// <c>Range.InsertFile</c> a temporary .htm file at a COLLAPSED range at 0 - the
        /// same call <see cref="ApplySignature"/> makes for signatures, i.e. the
        /// one HTML-into-Word route this codebase has proven. Word's HTML converter turns
        /// the markup into real Word structures inside the message body, so the result
        /// inherits the message style instead of sitting outside WordSection1 (the batch-A
        /// A1(ii) defect). The inserted LENGTH must be measured as a <c>Content.End</c>
        /// delta: a collapsed insert range does not grow to span what was inserted.
        /// </para>
        /// </summary>
        private static int InsertHtmlIntoDraftRegion(object document, string html, int draftEnd, int insertAt, bool hasBoundary)
        {
            dynamic doc = document;
            string path = WriteTemporaryHtmlFile(html, hasBoundary);
            try
            {
                if (draftEnd > 0)
                {
                    // The draft region's old content - replaced, not appended to,
                    // exactly like the plain-text path's Range(0, draftEnd).Text write.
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
        /// Q209 (a), decided 2026-11-18: the start of the empty paragraph directly above a reply's or forward's quoted
        /// header block - where the text and signature go, and the paragraph that then stays as the blank line
        /// between them and the quote. <c>Reply()</c> and <c>Forward()</c> leave two empty paragraphs above the header
        /// block for exactly this (Q149 cell C4, 6 of 6); the header block's first paragraph, where
        /// <c>_MailOriginal</c> starts, carries the separator line as its top border, and text written at its start
        /// took that border (12 of 12 measured replies and forwards).
        /// <para>
        /// When the paragraph above the header block is not empty - a draft someone typed into right above the quote -
        /// an empty one is split off its end, with its formatting; when the header block is the document's first
        /// paragraph, an empty one is put before it and stripped of the formatting it copied from the block
        /// (<see cref="QuoteSlotRules"/>). Either way nothing is written into the bordered paragraph.
        /// </para>
        /// </summary>
        private static int PrepareSlotAboveQuote(object document, int originalStart)
        {
            dynamic doc = document;
            int headerStart = ParagraphStartAt(document, originalStart);
            bool lastIsBlank = LastParagraphIsBlank(document, headerStart, out int lastStart);
            switch (QuoteSlotRules.Decide(headerStart, lastIsBlank))
            {
                case QuoteSlotAction.UseLastParagraph:
                    return lastStart;

                case QuoteSlotAction.SplitLastParagraph:
                {
                    // A paragraph mark just before the last paragraph's own: its text keeps its paragraph, and an empty
                    // paragraph with the same formatting - outside the header block - is left above the block.
                    object? at = null;
                    try
                    {
                        at = doc.Range(headerStart - 1, headerStart - 1);
                        ((dynamic)at!).InsertBefore("\r");
                    }
                    finally
                    {
                        ComObjects.Release(at);
                    }

                    return headerStart;
                }

                default:
                {
                    // The header block is the first paragraph: an empty paragraph before it copies its formatting, the
                    // top border with it, so that formatting is taken off again.
                    object? at = null;
                    object? paragraphs = null;
                    object? first = null;
                    object? borders = null;
                    try
                    {
                        at = doc.Range(0, 0);
                        ((dynamic)at!).InsertBefore("\r");
                        paragraphs = doc.Paragraphs;
                        first = ((dynamic)paragraphs!).Item(1);
                        ((dynamic)first!).Reset();
                        borders = ((dynamic)first).Borders;
                        ((dynamic)borders!).Enable = 0;
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                    {
                        // Best-effort: the text still goes above the block, perhaps with its border.
                    }
                    finally
                    {
                        ComObjects.Release(borders);
                        ComObjects.Release(first);
                        ComObjects.Release(paragraphs);
                        ComObjects.Release(at);
                    }

                    return 0;
                }
            }
        }

        /// <summary>
        /// The same for a text of which only what differs from the draft is written: what a person typed in the paragraph right
        /// above the header block stays in it, and no empty one is put below it at every edit.
        /// </summary>
        private static int EndOfDraftAboveQuote(object document, int originalStart)
        {
            int headerStart = ParagraphStartAt(document, originalStart);
            return headerStart == 0 || headerStart < originalStart ? PrepareSlotAboveQuote(document, originalStart)
                : LastParagraphIsBlank(document, headerStart, out int lastStart) ? lastStart : headerStart;
        }

        /// <summary>Whether there is a paragraph above the header block with nothing in it, and where the one above it starts.</summary>
        private static bool LastParagraphIsBlank(object document, int headerStart, out int lastStart)
        {
            lastStart = 0;
            if (headerStart <= 0)
            {
                return false;
            }

            dynamic doc = document;
            object? probe = null;
            object? paragraphs = null;
            object? paragraph = null;
            object? range = null;
            try
            {
                probe = doc.Range(headerStart - 1, headerStart - 1);
                paragraphs = ((dynamic)probe!).Paragraphs;
                paragraph = ((dynamic)paragraphs!).Item(1);
                range = ((dynamic)paragraph!).Range;
                lastStart = (int)((dynamic)range!).Start;
                return QuoteSlotRules.IsBlankParagraphText(TryGetString(() => (string?)((dynamic)range!).Text));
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
        private static int ParagraphStartAt(object document, int position)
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
                return (int)((dynamic)range!).Start;
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(paragraph);
                ComObjects.Release(paragraphs);
                ComObjects.Release(probe);
            }
        }

        private static string? TryGetString(Func<string?> getter)
        {
            try
            {
                return getter();
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// Writes the fragment as a self-contained utf-8 .htm file for Word's converter.
        /// It lives under the shared state root (v3.MD section 0.5.2), never in a mailbox
        /// path, and is deleted immediately after the insert; a trailing empty paragraph
        /// is added when a signature/quote region follows, so Word cannot merge the last
        /// body paragraph into it.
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

        private static void TryRestoreBookmark(object? bookmarksObject, string? name, int start, int end)
        {
            if (bookmarksObject == null || name == null || start < 0 || end < start)
            {
                return;
            }

            object? range = null;
            object? parentDoc = null;
            object? restored = null;
            try
            {
                dynamic bm = (dynamic)bookmarksObject;
                if ((bool)bm.Exists(name))
                {
                    return;
                }

                parentDoc = bm.Parent;
                range = ((dynamic)parentDoc!).Range(start, end);
                restored = bm.Add(name, range);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }
            finally
            {
                ComObjects.Release(restored);
                ComObjects.Release(range);
                ComObjects.Release(parentDoc);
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
