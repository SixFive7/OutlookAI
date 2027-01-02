// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The signature region: putting a signature in, taking one out, and its pictures.</summary>
    public static partial class ComposeDocument
    {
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
                    belowTheQuotesStart = WordRange.GetDocumentEnd(document) - quoteStart;
                    insertAt = QuoteSlot.PrepareSlotAboveQuote(document, quoteStart);
                }
                else
                {
                    insertAt = PrepareSlotAtTheEnd(document);
                }

                int endBefore = WordRange.GetDocumentEnd(document);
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

                int endAfter = WordRange.GetDocumentEnd(document);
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
                        throw new DraftWriteException(error ?? "SignatureInsertFailed");
                    }

                    // The rest of the draft is as the person left it, their own linked pictures too.
                    (int start, int end) = BookmarkSpan(bookmarks!, SignatureBookmark);
                    _ = EmbedLinkedPictures(document, start, end);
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
                TryRestoreBookmark(document, bookmarks, start, end);
                throw;
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(mark);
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
            int end = Math.Max(0, WordRange.GetDocumentEnd(document) - 1);
            (int lastStart, string? last) = WordRange.ParagraphAt(document, end);
            if (lastStart > 0 && QuoteSlotRules.IsBlankParagraphText(last))
            {
                return end;
            }

            WordRange.InsertParagraphMark(document, end);
            return end + 1;
        }

        /// <summary>
        /// Stores every linked picture above the quoted mail in the mail itself, in the text and beside it, and returns how many
        /// it did. Best effort: a picture that Word refuses stays linked, and no draft fails over it. Never one in the quoted
        /// mail: that is another person's, and what it links to on the web is not fetched for it. And never an Office object that
        /// a person linked to its workbook, which would follow it no longer.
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
                    : WordRange.GetDocumentEnd(document));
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
            int embedded = EmbedLinkedInText(document, start, end);
            try
            {
                // What floats beside the text, as a logo with text around it does, is no part of the text in Word.
                _ = DraftObjectScan.EachFloating(document, start, end, (shape, _) =>
                    embedded += DraftObjectScan.KindOfFloating(shape) != DraftObjectKind.EmbeddedObject && TryEmbed(shape) ? 1 : 0);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }

            return embedded;
        }

        private static int EmbedLinkedInText(object document, int start, int end)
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
                    try
                    {
                        shape = collection[i];

                        // wdInlineShapeLinkedPicture, and one that is a line across the page.
                        int type = (int)((dynamic)shape!).Type;
                        embedded += (type == 4 || type == 8) && TryEmbed(shape) ? 1 : 0;
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                    {
                    }
                    finally
                    {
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

        /// <summary>Stores a linked picture in the mail. False for one that is stored already, and for one that Word refuses.</summary>
        private static bool TryEmbed(object shape)
        {
            object? link = null;
            try
            {
                // For a stored picture Word gives null or refuses: there is nothing to do.
                link = ((dynamic)shape).LinkFormat;
                if (link == null)
                {
                    return false;
                }

                // First, or breaking the link leaves no picture behind.
                ((dynamic)link!).SavePictureWithDocument = true;
                ((dynamic)link!).BreakLink();
                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(link);
            }
        }
    }
}
