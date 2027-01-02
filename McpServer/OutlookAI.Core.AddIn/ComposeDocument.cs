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
    public static partial class ComposeDocument
    {
        /// <summary>The hidden bookmark over the signature region.</summary>
        public const string SignatureBookmark = "_MailAutoSig";

        /// <summary>The hidden bookmark over the quoted original of a reply or forward.</summary>
        public const string OriginalBookmark = "_MailOriginal";

        /// <summary>What a signature write answers when the signature's file is not there.</summary>
        public const string SignatureFileMissing = "SignatureFileMissing";

        /// <summary>What a signature write answers when Word found nothing in the signature's file to put in.</summary>
        public const string SignatureFileEmpty = "InsertFileAddedNothing";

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

            return WordRange.GetDocumentEnd(document);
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
                DraftRegion.Read(document, start, end, objects)?.Markdown ?? DraftRegion.ReadWithTokens(document, start, end, objects));
        }

        /// <summary>
        /// Why nothing is done to a draft Outlook gives no view into. <paramref name="consequence"/> comes behind the cause.
        /// </summary>
        internal static string LookRefusal(string failure, string consequence) =>
            "Outlook did not say what pictures and tables the draft holds (" + failure + ")" + consequence + ". Try again in a moment";

        /// <summary>The text of the draft region, the signature and the quoted mail (<see cref="WordRange.ReadWholeText"/>).</summary>
        internal static string ReadWholeText(object document) => WordRange.ReadWholeText(document);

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
                    WordRange.CountOf((object)draft.InlineShapes) + DraftObjectScan.EachFloating(document, 0, draftEnd),
                    WordRange.CountOf((object)draft.Tables));
            }
            finally
            {
                ComObjects.Release(range);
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

        // ------------------------------------------------------------------ the marks around a write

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
                moved = WordRange.GetDocumentEnd(document) - boundary.DocumentEnd;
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
    }
}
