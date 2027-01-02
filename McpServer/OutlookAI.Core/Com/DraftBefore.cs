// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a draft held before its text was written, read without an inspector, for the check of the saved draft at the end
    /// (<see cref="DraftReadBack"/>).
    /// </summary>
    internal sealed class DraftBefore
    {
        private readonly int _format;

        /// <summary>Where the quoted mail starts in <see cref="PlainText"/>; -1 when none is known there.</summary>
        private readonly int _plainQuote;

        /// <summary>Where the signature stands in <see cref="PlainText"/>; null when none is known there.</summary>
        private readonly (int Start, int End)? _plainSignature;

        internal DraftBefore(
            IReadOnlyList<int>? recipients, string? subject, string? html, string? plainText, int format,
            IReadOnlyCollection<string> signatures)
        {
            Recipients = recipients;
            Subject = subject;
            Html = html == null ? null : StoredBody.OfHtml(html);
            PlainText = plainText;
            _format = format;
            _plainQuote = UnmarkedQuote.FindHeader(plainText);
            _plainSignature = plainText == null
                ? null
                : UnmarkedSignature.Find(plainText, _plainQuote < 0 ? plainText.Length : _plainQuote, signatures);
            QuotedByAnotherProgram = Html != null
                ? UnmarkedDraft.IsQuotedByAnotherProgram(Html, subject)
                : format == DraftFormat.Plain && _plainQuote < 0 && UnmarkedQuote.HasQuotedLines(plainText);
        }

        /// <summary>
        /// How many recipients To, Cc and Bcc have, or null when Outlook would not say: then a kind is checked only when an
        /// update replaced it.
        /// </summary>
        internal IReadOnlyList<int>? Recipients { get; private set; }

        /// <summary>The names of its attachments, the pictures in its text among them; null when Outlook would not say.</summary>
        internal IReadOnlyList<string>? Attachments { get; private set; }

        internal string? Subject { get; private set; }

        /// <summary>The body of an HTML draft; null for one in another format.</summary>
        internal StoredBody? Html { get; }

        /// <summary>
        /// Whether another mail program put the quoted mail there: in HTML as <see cref="UnmarkedDraft.IsQuotedByAnotherProgram"/>
        /// tells it, in plain text by a "&gt;" before each line.
        /// </summary>
        internal bool QuotedByAnotherProgram { get; }

        /// <summary>
        /// The text of a plain-text or rich-text draft; null for an HTML one. Outlook makes HTML of a rich-text draft too when
        /// asked, but without its markers, so there the text is as good and says what is meant.
        /// </summary>
        internal string? PlainText { get; }

        /// <summary>
        /// The draft's own text, above its signature and its quoted mail: an HTML draft's by its characters. Null for a
        /// rich-text draft, whose signature and quote cannot be told from it here.
        /// </summary>
        internal string? OwnText
        {
            get
            {
                if (_format != DraftFormat.Plain)
                {
                    return _format == DraftFormat.Html ? Html!.Before : null;
                }

                int end = _plainSignature?.Start ?? (_plainQuote < 0 ? PlainText!.Length : _plainQuote);
                return PlainText!.Substring(0, end);
            }
        }

        /// <summary>
        /// What the stored draft has and its open document shows nowhere, the quoted mail or the signature; null when it shows
        /// both. A new text would take the place of a part that is not marked in the document, and nothing would tell. In their
        /// own window a person may have taken a part out, so there only a quote of another mail program is named, which no
        /// document marks.
        /// </summary>
        internal string? NotShownIn(DraftAsOpened opened)
        {
            if (QuotedByAnotherProgram && opened.Quote == null)
            {
                return DraftPart.Quote;
            }

            if (opened.OnScreen)
            {
                return null;
            }

            bool quote = Html?.Quote ?? _plainQuote >= 0;
            bool signature = Html?.Signature ?? _plainSignature != null;
            return quote && opened.Quote == null ? DraftPart.Quote
                : signature && opened.Signature == null ? DraftPart.Signature
                : null;
        }

        internal static DraftBefore Read(object item)
        {
            int format = DraftFormat.Of(item);
            bool plain = DraftFormat.HasNoMarkers(format);
            return new DraftBefore(
                ReadRecipients(item),
                OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject),
                plain ? null : OutlookComSession.TryGetString(() => (string?)((dynamic)item).HTMLBody) ?? string.Empty,
                plain ? OutlookComSession.TryGetString(() => (string?)((dynamic)item).Body) ?? string.Empty : null,
                format,
                plain ? UnmarkedSignature.ReadInstalled() : Array.Empty<string>())
            {
                Attachments = OutlookComSession.AttachmentFileNames(item),
            };
        }

        /// <summary>
        /// Everything the draft held. In one Outlook has just made with <c>Reply</c>, <c>ReplyAll</c> or <c>Forward</c> that is
        /// the quoted mail, an HTML draft's by its characters.
        /// </summary>
        internal string Everything => Html?.All ?? PlainText ?? string.Empty;

        /// <summary>How many recipients of each kind the draft has to have with these on top of its own; null where that is not known.</summary>
        internal IReadOnlyList<int?> CountsWith(int to, int cc, int bcc) =>
            new[] { Recipients?[0] + to, Recipients?[1] + cc, Recipients?[2] + bcc };

        /// <summary>The same with a kind's own list replaced where a number is given, which is known whatever was there.</summary>
        internal IReadOnlyList<int?> CountsReplacing(int? to, int? cc, int? bcc) =>
            new[] { to ?? Recipients?[0], cc ?? Recipients?[1], bcc ?? Recipients?[2] };

        /// <summary>
        /// For a draft the person has open in a window: takes its recipients and its subject as <paramref name="item"/> has them
        /// after that window was saved. A name typed in the To line is a recipient only then.
        /// </summary>
        internal void TakeHeadOf(object item)
        {
            Recipients = ReadRecipients(item);
            Subject = OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject);
        }

        /// <summary>What <paramref name="item"/>, opened again after its last save, holds now.</summary>
        internal static StoredDraft ReadStored(object item)
        {
            bool plain = DraftFormat.HasNoMarkers(DraftFormat.Of(item));
            IReadOnlyList<string>? attachments = OutlookComSession.AttachmentFileNames(item);
            return new StoredDraft
            {
                Html = plain ? null : OutlookComSession.TryGetString(() => (string?)((dynamic)item).HTMLBody) ?? string.Empty,
                PlainText = plain ? OutlookComSession.TryGetString(() => (string?)((dynamic)item).Body) : null,
                Subject = OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject),
                Recipients = ReadRecipients(item),
                Attachments = attachments?.Count,
                Files = attachments == null ? (int?)null : FilesIn(attachments),
                Importance = ComObjects.TryGetValue(() => (int)((dynamic)item).Importance),
                ReadReceipt = ComObjects.TryGetValue(() => (bool)((dynamic)item).ReadReceiptRequested),
            };
        }

        /// <summary>
        /// How many of the files this draft had are not among <paramref name="now"/>, the names of those it has since. A picture
        /// of the text is no such file: Outlook names those anew at each save, and may keep one where there were two.
        /// </summary>
        internal int FilesLostIn(IReadOnlyList<string>? now)
        {
            return Attachments == null || now == null
                ? 0
                : Math.Max(0, Math.Min(Attachments.Count - now.Count, Attachments.Count(IsAFile) - now.Count(IsAFile)));
        }

        private static bool IsAFile(string name) => !OpenDraftWindow.IsNamedForTheText(name);

        /// <summary>
        /// How many of these names are surely of files beside the text. When Outlook writes the text of a mail that another
        /// program made, it gives the pictures in it names of its own, and two that are the same can become one. So a picture
        /// is not counted, nor a name without an ending that says what it is.
        /// </summary>
        internal static int FilesIn(IEnumerable<string> names) => names.Count(name => IsAFile(name) && !CanBeInTheText.IsMatch(name));

        private static readonly Regex CanBeInTheText = new Regex(
            @"(^[^.]*|\.(png|jpe?g|jpe|jfif|gif|bmp|dib|tiff?|emz|wmz|emf|wmf|svg|webp|heic|avif|ico|bin|dat|tmp|mso))$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        /// <summary>How many recipients of each kind, or null when Outlook would not say it of all of them.</summary>
        private static IReadOnlyList<int>? ReadRecipients(object item)
        {
            object? recipients = null;
            try
            {
                recipients = ((dynamic)item).Recipients;
                int count = (int)((dynamic)recipients!).Count;
                int[] ofKind = new int[3];
                for (int i = 1; i <= count; i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = ((dynamic)recipients)[i];
                        int type = (int)((dynamic)recipient!).Type; // 1 To, 2 Cc, 3 Bcc
                        if (type >= 1 && type <= ofKind.Length)
                        {
                            ofKind[type - 1]++;
                        }
                    }
                    finally
                    {
                        ComObjects.Release(recipient);
                    }
                }

                return ofKind;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return null;
            }
            finally
            {
                ComObjects.Release(recipients);
            }
        }
    }
}
