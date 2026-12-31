// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The quoted mail in a compose document Outlook marked none in.
    /// <para>
    /// In an HTML reply or forward Outlook puts the hidden bookmark <c>_MailOriginal</c> over the quoted mail, and
    /// <see cref="ComposeDocument"/> keeps everything from there on. A reply to a PLAIN-TEXT mail has no such bookmark, and
    /// plain text could not store one, so the whole document counted as the draft: the new text took the place of the
    /// quoted mail wherever no signature stood between the two. This finds where the quote begins and
    /// puts the bookmark there, in the open document; every member of <see cref="ComposeDocument"/> then treats that draft
    /// as it treats an HTML one. Plain text stores none of it. In a saved draft only for plain text and rich text: in an HTML
    /// one Outlook marks the quote itself, and a mark of ours would be stored with the mail.
    /// </para>
    /// <para>
    /// The quoted mail may have been written in Outlook too, and Outlook sends both of its hidden marks along with an HTML
    /// mail. In a reply Outlook has just made, <see cref="MarkWhatIsThere"/> takes neither for the draft's own.
    /// </para>
    /// </summary>
    public static class UnmarkedQuote
    {
        /// <summary>How far below Outlook's line above the quote the quoted mail's header lines are looked for.</summary>
        private const int HeaderLinesLookedAt = 6;

        /// <summary>The most characters a header line's name has before its colon: longer is a sentence, not a name.</summary>
        private const int LongestHeaderName = 40;

        /// <summary>The hyphens Outlook puts on either side of its caption, with no space between.</summary>
        private const int CaptionHyphens = 5;

        /// <summary>
        /// Where Outlook's own line above a quoted plain-text mail starts in <paramref name="text"/>, or -1. The line is a
        /// caption with five hyphens against it on either side - <c>-----Original Message-----</c>, in the language of the
        /// Outlook that made the reply - and the quoted mail's header lines follow it, <c>From: ...</c> and <c>Sent: ...</c>
        /// first. All of it is required, so a ruled-off heading in the person's own text is not taken for a quote. A prefix
        /// Outlook was told to put before each quoted line, such as "> ", may stand before them.
        /// </summary>
        public static int FindHeader(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return -1;
            }

            int lineStart = 0;
            while (lineStart < text!.Length)
            {
                int lineEnd = EndOfLine(text, lineStart);
                if (IsCaptionLine(text, lineStart, lineEnd) && HeaderLinesFollow(text, lineEnd))
                {
                    return lineStart;
                }

                lineStart = lineEnd + 1;
            }

            return -1;
        }

        /// <summary>
        /// Whether a line of <paramref name="text"/> has the "&gt;" that mail programs put before each line of a mail they quote
        /// in plain text. Asked of a text <see cref="FindHeader"/> finds nothing in: the words above such a quote differ from
        /// program to program and from language to language, so that there is one can be told, and not where it begins.
        /// </summary>
        internal static bool HasQuotedLines(string? text)
        {
            for (int at = 0; at < (text?.Length ?? 0); at = EndOfLine(text!, at) + 1)
            {
                if (text![at] == '>')
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// For a draft Outlook has just made with <c>Reply</c>, <c>ReplyAll</c> or <c>Forward</c>, before anything is written
        /// in it: what it holds is the quoted mail, whatever stands above that and in whatever language, so the bookmark goes
        /// over all of it from the first paragraph with text on. Never for a new mail, whose template is no quote. A signature
        /// Outlook put in above the quote itself stays out of it. In a draft of any format: where Outlook marked the quote
        /// itself, that mark stays unless text of the quoted mail stands above it, for then it came along with that mail.
        /// True when the bookmark was put; false when it was there already or the document holds no text.
        /// </summary>
        public static bool MarkWhatIsThere(object document)
        {
            return Mark(document, (bookmarks, marked) =>
            {
                (int start, int end) = FirstText(document, BelowOutlooksSignature(document, bookmarks));
                return marked >= 0 && marked < end ? -1 : start;
            });
        }

        /// <summary>
        /// For a draft that may hold a person's own text: the quote begins at the line Outlook puts above it
        /// (<see cref="FindHeader"/>). True when the bookmark was put; false when the document has it already or no such line.
        /// </summary>
        public static bool MarkFromItsHeader(object document)
        {
            return Mark(document, (_, marked) => marked >= 0 ? -1 : HeaderIn(document));
        }

        /// <summary>
        /// The end of the signature Outlook put in above the quote and marked, else 0. A signature's mark with text above it
        /// came along with the quoted mail and is its sender's: that mark goes and its text stays, so that nothing written
        /// above "the signature" takes the place of what the sender wrote above his.
        /// </summary>
        private static int BelowOutlooksSignature(object document, object bookmarks)
        {
            dynamic bm = (dynamic)bookmarks;
            if (!(bool)bm.Exists(ComposeDocument.SignatureBookmark))
            {
                return 0;
            }

            (int start, int end) = ComposeDocument.BookmarkSpan(bookmarks, ComposeDocument.SignatureBookmark);
            if (start == 0 || QuoteSlotRules.IsBlankParagraphText(TextBetween(document, 0, start)))
            {
                return end;
            }

            object? mark = null;
            try
            {
                mark = bm.Item(ComposeDocument.SignatureBookmark);
                ((dynamic)mark!).Delete();
            }
            finally
            {
                ComObjects.Release(mark);
            }

            return 0;
        }

        /// <summary>
        /// The first paragraph with text at or after <paramref name="from"/>, or (-1, -1). Asked of Word paragraph by
        /// paragraph: a link above it takes positions its text does not show, so a place in the text is not one in the document.
        /// </summary>
        private static (int Start, int End) FirstText(object document, int from)
        {
            dynamic doc = document;
            object? rest = null;
            object? paragraphs = null;
            try
            {
                rest = doc.Range(from, ComposeDocument.GetDocumentEnd(document));
                paragraphs = ((dynamic)rest!).Paragraphs;
                int count = (int)((dynamic)paragraphs!).Count;
                for (int i = 1; i <= count; i++)
                {
                    (int start, int end) = ParagraphSpan(paragraphs, i);
                    start = Math.Max(start, from);
                    if (start < end && !QuoteSlotRules.IsBlankParagraphText(TextBetween(document, start, end)))
                    {
                        return (start, end);
                    }
                }

                return (-1, -1);
            }
            finally
            {
                ComObjects.Release(paragraphs);
                ComObjects.Release(rest);
            }
        }

        private static (int Start, int End) ParagraphSpan(object paragraphs, int index)
        {
            object? paragraph = null;
            object? range = null;
            try
            {
                paragraph = ((dynamic)paragraphs).Item(index);
                range = ((dynamic)paragraph!).Range;
                return ((int)((dynamic)range!).Start, (int)((dynamic)range).End);
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(paragraph);
            }
        }

        private static string TextBetween(object document, int start, int end)
        {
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

        private static int HeaderIn(object document)
        {
            string text = ComposeDocument.ReadWholeText(document);
            int found = FindHeader(text);
            return found < 0 ? found : PositionOf(document, text, found);
        }

        /// <summary>
        /// Puts the bookmark from where <paramref name="findStart"/> says to the end, unless that is below 0. It is given the
        /// document's bookmarks and where the bookmark starts now, -1 when there is none.
        /// </summary>
        private static bool Mark(object document, Func<object, int, int> findStart)
        {
            dynamic doc = document;
            object? bookmarks = null;
            object? quote = null;
            object? mark = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;

                // Outlook's marks are hidden bookmarks, invisible to Exists() unless ShowHidden is on.
                bm.ShowHidden = true;
                int marked = (bool)bm.Exists(ComposeDocument.OriginalBookmark)
                    ? ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.OriginalBookmark).Start
                    : -1;
                int start = findStart(bookmarks!, marked);
                if (start < 0)
                {
                    return false;
                }

                quote = doc.Range(start, ComposeDocument.GetDocumentEnd(document));
                mark = bm.Add(ComposeDocument.OriginalBookmark, quote);
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(quote);
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>
        /// The document position of character <paramref name="index"/> of the document's text. The two are the same number
        /// while the document holds nothing but characters; a field - a web address Word made a link of - takes positions
        /// its text does not show. Then the paragraph is counted, and the character counted from its start.
        /// </summary>
        internal static int PositionOf(object document, string text, int index)
        {
            if (index >= text.Length || ComposeDocument.GetDocumentEnd(document) == text.Length)
            {
                return index;
            }

            int paragraphsBefore = 0;
            int paragraphStart = 0;
            for (int i = 0; i < index; i++)
            {
                if (text[i] == '\r')
                {
                    paragraphsBefore++;
                    paragraphStart = i + 1;
                }
            }

            dynamic doc = document;
            object? paragraphs = null;
            object? paragraph = null;
            object? range = null;
            try
            {
                paragraphs = doc.Paragraphs;
                paragraph = ((dynamic)paragraphs!).Item(paragraphsBefore + 1);
                range = ((dynamic)paragraph!).Range;
                return (int)((dynamic)range!).Start + (index - paragraphStart);
            }
            finally
            {
                ComObjects.Release(range);
                ComObjects.Release(paragraph);
                ComObjects.Release(paragraphs);
            }
        }

        private static int EndOfLine(string text, int start)
        {
            int end = text.IndexOfAny(LineEnds, start);
            return end < 0 ? text.Length : end;
        }

        /// <summary>Word ends a paragraph with a carriage return and breaks a line with a vertical tab; a stored body uses both line-end characters.</summary>
        private static readonly char[] LineEnds = { '\r', '\n', '\v' };

        private static bool IsCaptionLine(string text, int start, int end)
        {
            start = SkipPrefix(text, start, end);
            while (end > start && char.IsWhiteSpace(text[end - 1]))
            {
                end--;
            }

            int left = start;
            while (left < end && text[left] == '-')
            {
                left++;
            }

            int right = end;
            while (right > left && text[right - 1] == '-')
            {
                right--;
            }

            if (left - start != CaptionHyphens || end - right != CaptionHyphens
                || char.IsWhiteSpace(text[left]) || char.IsWhiteSpace(text[right - 1]))
            {
                return false;
            }

            for (int i = left; i < right; i++)
            {
                if (char.IsLetter(text[i]))
                {
                    return true;
                }
            }

            return false;
        }

        private static bool HeaderLinesFollow(string text, int captionEnd)
        {
            int inARow = 0;
            int at = captionEnd + 1;
            for (int seen = 0; seen < HeaderLinesLookedAt && at < text.Length;)
            {
                int end = EndOfLine(text, at);
                int start = SkipPrefix(text, at, end);
                at = end + 1;
                if (start >= end)
                {
                    // An empty line, or the second character of a line end.
                    continue;
                }

                seen++;
                inARow = IsHeaderLine(text, start, end) ? inARow + 1 : 0;
                if (inARow == 2)
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>A name without a colon in it, then a colon (the full-width one of Chinese and Japanese too), then a value.</summary>
        private static bool IsHeaderLine(string text, int start, int end)
        {
            for (int i = start; i < end && i - start <= LongestHeaderName; i++)
            {
                if (text[i] == ':' || text[i] == '\uFF1A')
                {
                    return i > start && i + 1 < end;
                }
            }

            return false;
        }

        private static int SkipPrefix(string text, int start, int end)
        {
            while (start < end && (char.IsWhiteSpace(text[start]) || text[start] == '>' || text[start] == '|'))
            {
                start++;
            }

            return start;
        }
    }
}
