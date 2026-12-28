using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The quoted mail in a compose document Outlook marked none in (question 223, 2026-12-28).
    /// <para>
    /// In an HTML reply or forward Outlook puts the hidden bookmark <c>_MailOriginal</c> over the quoted mail, and
    /// <see cref="ComposeDocument"/> keeps everything from there on. A reply to a PLAIN-TEXT mail has no such bookmark, and
    /// plain text could not store one, so the whole document counted as the draft: until this class the new text took the
    /// place of the quoted mail, wherever no signature stood between the two. It finds where the quote begins and
    /// puts the bookmark there, in the open document; every member of <see cref="ComposeDocument"/> then treats that draft
    /// as it treats an HTML one. Nothing of it is stored: the next one to open the draft marks it again.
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
        /// For a draft Outlook has just made with <c>Reply</c>, <c>ReplyAll</c> or <c>Forward</c>: what it holds already is
        /// the quote - whatever its form, a prefix before every line included - so the bookmark goes over all of it, from
        /// the first line with text on, below a signature Outlook put in itself. True when it was put; false when the
        /// document has the bookmark already or holds no text.
        /// </summary>
        public static bool MarkWhatIsThere(object document)
        {
            return Mark(document, (text, from) => FirstText(text, from));
        }

        /// <summary>
        /// For a saved draft in a format that stores no bookmarks: the quote begins at the line Outlook puts above it
        /// (<see cref="FindHeader"/>). True when the bookmark was put; false when the document has it already or no such line.
        /// </summary>
        public static bool MarkFromItsHeader(object document)
        {
            return Mark(document, (text, _) => FindHeader(text));
        }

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

        /// <summary>The start of the first line with text on it at or after <paramref name="from"/>, or -1.</summary>
        internal static int FirstText(string? text, int from)
        {
            if (text == null)
            {
                return -1;
            }

            int lineStart = Math.Max(0, from);
            while (lineStart < text.Length)
            {
                int lineEnd = EndOfLine(text, lineStart);
                if (!QuoteSlotRules.IsBlankParagraphText(text.Substring(lineStart, lineEnd - lineStart)))
                {
                    return lineStart;
                }

                lineStart = lineEnd + 1;
            }

            return -1;
        }

        private static bool Mark(object document, Func<string, int, int> findStart)
        {
            dynamic doc = document;
            object? bookmarks = null;
            object? content = null;
            object? quote = null;
            object? mark = null;
            try
            {
                bookmarks = doc.Bookmarks;
                dynamic bm = (dynamic)bookmarks!;

                // Outlook's marks are hidden bookmarks, invisible to Exists() unless ShowHidden is on.
                bm.ShowHidden = true;
                if ((bool)bm.Exists(ComposeDocument.OriginalBookmark))
                {
                    return false;
                }

                content = doc.Content;
                string text = (string?)((dynamic)content!).Text ?? string.Empty;
                int from = (bool)bm.Exists(ComposeDocument.SignatureBookmark)
                    ? ComposeDocument.BookmarkSpan(bookmarks!, ComposeDocument.SignatureBookmark).End
                    : 0;
                int found = findStart(text, from);
                if (found < 0)
                {
                    return false;
                }

                int start = PositionOf(document, text, found);
                quote = doc.Range(start, ComposeDocument.GetDocumentEnd(document));
                mark = bm.Add(ComposeDocument.OriginalBookmark, quote);
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(quote);
                ComObjects.Release(content);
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

        internal static int EndOfLine(string text, int start)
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
