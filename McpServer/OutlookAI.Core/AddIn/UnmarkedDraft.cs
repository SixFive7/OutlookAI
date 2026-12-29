using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A draft in which Outlook marked no signature or no quoted mail, for <c>update_draft</c> and the pane alike: what can be
    /// told by its words gets the mark (<see cref="UnmarkedQuote"/>, <see cref="UnmarkedSignature"/>), and where the quoted
    /// mail cannot be told from the person's own text, nothing may take the place of either.
    /// </summary>
    public static class UnmarkedDraft
    {
        /// <summary>What the pane says when a new text would take the place of the mail the draft answers.</summary>
        public const string NoNewText =
            "This reply was begun in another mail program, and Outlook does not show where the mail it answers begins. Select "
            + "the text to change and use \"Edit selection only\", or start the reply again with Outlook's own Reply. The draft is as it was.";

        /// <summary>What the pane says when a signature would go below the mail the draft answers.</summary>
        public const string NoSignature =
            "This reply was begun in another mail program, and Outlook does not show where the mail it answers begins, so the "
            + "signature would go below that. Start the reply again with Outlook's own Reply. The draft is as it was.";

        /// <summary>
        /// Puts Outlook's two marks into the open <paramref name="document"/> of <paramref name="item"/> where they can be told
        /// by the words there. Only in a plain-text or rich-text draft: in an HTML one Outlook marks both itself, and a mark of
        /// ours would be stored with the mail. Never in a reply Outlook has just made (<see cref="UnmarkedQuote.MarkWhatIsThere"/>).
        /// </summary>
        public static void Mark(object document, object? item) => Mark(document, item, UnmarkedSignature.ReadInstalled);

        /// <summary>The same with <paramref name="readSignatures"/> for the person's signature folder.</summary>
        internal static void Mark(object document, object? item, Func<IReadOnlyCollection<string>> readSignatures)
        {
            if (item == null || !DraftFormat.HasNoMarkers(DraftFormat.Of(item)))
            {
                return;
            }

            _ = UnmarkedQuote.MarkFromItsHeader(document);
            _ = UnmarkedSignature.Mark(document, readSignatures);
        }

        /// <summary>
        /// Whether the draft answers a mail that nothing in its open <paramref name="document"/> shows the start of, after
        /// <see cref="Mark"/>: a reply that was begun on a phone, in a browser or in another mail program. What shows it is what
        /// is stored of <paramref name="item"/>, because Word keeps none of the marks other programs put on a quoted mail.
        /// </summary>
        public static bool QuoteIsNotTold(object document, object? item)
        {
            if (item == null || ComposeDocument.ReadThreadText(document).Length > 0)
            {
                return false;
            }

            switch (DraftFormat.Of(item))
            {
                case DraftFormat.Html:
                    string? html = StoredHtml(item);
                    return html != null && StoredBody.OfHtml(html).QuotedByAnotherProgram;
                case DraftFormat.Plain:
                    return UnmarkedQuote.HasQuotedLines(ComposeDocument.ReadWholeText(document));
                default:
                    return false;
            }
        }

        /// <summary>
        /// The HTML the draft was last saved with, null for one that was never saved. The open mail itself answers with what
        /// Word makes of its document.
        /// </summary>
        private static string? StoredHtml(object item)
        {
            object? session = null;
            object? folder = null;
            object? stored = null;
            try
            {
                string? id = (string?)((dynamic)item).EntryID;
                if (string.IsNullOrEmpty(id))
                {
                    return null;
                }

                session = ((dynamic)item).Session;
                folder = ((dynamic)item).Parent;
                stored = ((dynamic)session!).GetItemFromID(id, (string?)((dynamic)folder!).StoreID);
                return (string?)((dynamic)stored!).HTMLBody;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return null;
            }
            finally
            {
                ComObjects.Release(stored);
                ComObjects.Release(folder);
                ComObjects.Release(session);
            }
        }
    }
}
