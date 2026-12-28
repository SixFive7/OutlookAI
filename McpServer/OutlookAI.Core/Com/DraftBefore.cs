using System;
using System.Collections.Generic;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// What a draft held before its text was written, read without an inspector, so that what the writing brought in by
    /// accident can be told from it and taken out again (question 223, 2026-12-28).
    /// <para>
    /// While a draft is written, its hidden window has the keyboard inside Outlook for 0.1 to 0.9 seconds. Nothing on the
    /// screen shows it, and it touches only a person who is typing in Outlook itself at that moment: the keys go into the
    /// hidden mail, into its To line in every one of 12 drafts measured, and Outlook made recipients of them when the window
    /// closed, or changed the one that was there. They are taken out here. What the person was typing misses those keys: that
    /// cannot be repaired from here. Keys that end up in the text are found when the draft is read back
    /// (<see cref="DraftReadBack"/>).
    /// </para>
    /// <para>
    /// A draft the person has open is another matter: Outlook hands out his window, and what he typed there and did not save
    /// yet is his (<see cref="TakeHeadOf"/>).
    /// </para>
    /// </summary>
    internal sealed class DraftBefore
    {
        private readonly int _format;

        /// <summary>Where the quoted mail starts in <see cref="PlainText"/>; -1 when none is known there.</summary>
        private readonly int _plainQuote;

        /// <summary>Where the signature stands in <see cref="PlainText"/>; null when none is known there.</summary>
        private readonly (int Start, int End)? _plainSignature;

        internal DraftBefore(
            IReadOnlyList<RecipientKey>? recipients, string? subject, string? html, string? plainText, int format,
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
        }

        /// <summary>The recipients, or null when Outlook would not say: then none is touched and none is checked.</summary>
        internal IReadOnlyList<RecipientKey>? Recipients { get; private set; }

        /// <summary>
        /// The recipients put back that Outlook could not find again, by address or by name: they stand in the draft as text.
        /// </summary>
        internal List<RecipientKey> NotFoundAgain { get; } = new List<RecipientKey>();

        /// <summary>
        /// How many recipients <see cref="RestoreRecipients"/> took out or put back as they were: more than none means that
        /// somebody was typing in Outlook while the text was written. For the log.
        /// </summary>
        internal int RecipientsRestored { get; private set; }

        /// <summary>The subject.</summary>
        internal string? Subject { get; private set; }

        /// <summary>The body of an HTML draft; null for one in another format.</summary>
        internal StoredBody? Html { get; }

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
        /// What the stored draft has and its open document shows nowhere, the quoted mail or the signature: null when it shows
        /// both. A new text would take the place of a part that is not marked in the document, and nothing would tell. Pure.
        /// </summary>
        internal string? NotShownIn(DraftAsOpened opened)
        {
            bool quote = Html?.Quote ?? _plainQuote >= 0;
            bool signature = Html?.SignatureFirst ?? _plainSignature != null;
            return quote && opened.Quote == null ? DraftPart.Quote
                : signature && opened.Signature == null ? DraftPart.Signature
                : null;
        }

        /// <summary>Reads what <paramref name="item"/> holds.</summary>
        internal static DraftBefore Read(object item)
        {
            int format = DraftFormat.Of(item);
            bool plain = HasNoMarkers(format);
            return new DraftBefore(
                ReadRecipients(item),
                OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject),
                plain ? null : OutlookComSession.TryGetString(() => (string?)((dynamic)item).HTMLBody) ?? string.Empty,
                plain ? OutlookComSession.TryGetString(() => (string?)((dynamic)item).Body) ?? string.Empty : null,
                format,
                plain ? UnmarkedSignature.ReadInstalled() : Array.Empty<string>());
        }

        /// <summary>
        /// Everything the draft held. In one Outlook has just made with <c>Reply</c>, <c>ReplyAll</c> or <c>Forward</c> that is
        /// the quoted mail, an HTML draft's by its characters.
        /// </summary>
        internal string Everything => Html?.All ?? PlainText ?? string.Empty;

        /// <summary>How many recipients of each kind the draft has to have with these on top of its own, or null.</summary>
        internal IReadOnlyList<int>? CountsWith(int to, int cc, int bcc)
        {
            return Recipients == null ? null : new[] { Count(1) + to, Count(2) + cc, Count(3) + bcc };
        }

        /// <summary>The same with a kind's own list replaced where a number is given, or null.</summary>
        internal IReadOnlyList<int>? CountsReplacing(int? to, int? cc, int? bcc)
        {
            return Recipients == null ? null : new[] { to ?? Count(1), cc ?? Count(2), bcc ?? Count(3) };
        }

        private int Count(int type) => Recipients!.Count(r => r.Type == type);

        /// <summary>
        /// For a draft that was open in a window of the person's: its recipients and its subject are as <paramref name="item"/>,
        /// opened again after that window was saved, has them. What was typed there is the person's own, and nothing of it is
        /// taken out or put back.
        /// </summary>
        internal void TakeHeadOf(object item)
        {
            Recipients = ReadRecipients(item);
            Subject = OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject);
        }

        /// <summary>
        /// Gives <paramref name="item"/> the recipients it had before its text was written, and counts the ones that had to go
        /// (<see cref="RecipientsRestored"/>). The item is not saved here.
        /// </summary>
        internal void RestoreRecipients(object item)
        {
            IReadOnlyList<RecipientKey>? now = Recipients == null ? null : ReadRecipients(item);
            RecipientRepair? repair = now == null ? null : RecipientRepair.Plan(Recipients!, now);
            if (repair == null || repair.Remove.Count == 0)
            {
                return;
            }

            object? recipients = null;
            try
            {
                recipients = ((dynamic)item).Recipients;
                foreach (int position in repair.Remove)
                {
                    ((dynamic)recipients!).Remove(position);
                }

                foreach (RecipientKey again in repair.PutBack)
                {
                    // By its address, which is one person's; by its name only where Outlook cannot find the address.
                    if (!Add(recipients!, again.Address, again.Type, keepAnyway: false)
                        && !Add(recipients!, again.Text, again.Type, keepAnyway: true)
                        && again.Address.Length > 0)
                    {
                        NotFoundAgain.Add(again);
                    }
                }

                RecipientsRestored = repair.Remove.Count;
            }
            finally
            {
                ComObjects.Release(recipients);
            }
        }

        /// <summary>Adds a recipient and has Outlook find it. True when it did; when not, it stays only where asked.</summary>
        private static bool Add(object recipients, string text, int type, bool keepAnyway)
        {
            if (text.Length == 0)
            {
                return false;
            }

            object? recipient = null;
            try
            {
                recipient = ((dynamic)recipients).Add(text);
                ((dynamic)recipient!).Type = type;
                bool found = (bool)((dynamic)recipient).Resolve();
                if (!found && !keepAnyway)
                {
                    ((dynamic)recipient).Delete();
                }

                return found;
            }
            finally
            {
                ComObjects.Release(recipient);
            }
        }

        /// <summary>
        /// Whether a draft in this format gives no HTML with Outlook's markers in it. A rich-text one keeps them in its own
        /// format, where Word finds them again and nothing else reads them.
        /// </summary>
        private static bool HasNoMarkers(int format) => format == DraftFormat.Plain || format == DraftFormat.RichText;

        /// <summary>What <paramref name="item"/>, opened again after its last save, holds now.</summary>
        internal static StoredDraft ReadStored(object item)
        {
            bool plain = HasNoMarkers(DraftFormat.Of(item));
            IReadOnlyList<RecipientKey>? recipients = ReadRecipients(item);
            return new StoredDraft
            {
                Html = plain ? null : OutlookComSession.TryGetString(() => (string?)((dynamic)item).HTMLBody) ?? string.Empty,
                PlainText = plain ? OutlookComSession.TryGetString(() => (string?)((dynamic)item).Body) : null,
                Subject = OutlookComSession.TryGetString(() => (string?)((dynamic)item).Subject),
                Recipients = recipients == null ? null : new[] { 1, 2, 3 }.Select(type => recipients.Count(r => r.Type == type)).ToArray(),
                Attachments = CountAttachments(item),
            };
        }

        private static int? CountAttachments(object item)
        {
            object? attachments = null;
            try
            {
                attachments = ((dynamic)item).Attachments;
                return (int)((dynamic)attachments!).Count;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return null;
            }
            finally
            {
                ComObjects.Release(attachments);
            }
        }

        /// <summary>Every recipient, or null when Outlook would not say all of them: half a list must never decide who is removed.</summary>
        private static IReadOnlyList<RecipientKey>? ReadRecipients(object item)
        {
            object? recipients = null;
            try
            {
                recipients = ((dynamic)item).Recipients;
                int count = (int)((dynamic)recipients!).Count;
                List<RecipientKey> read = new List<RecipientKey>(count);
                for (int i = 1; i <= count; i++)
                {
                    object? recipient = null;
                    try
                    {
                        recipient = ((dynamic)recipients)[i];
                        dynamic one = (dynamic)recipient!;
                        read.Add(new RecipientKey((int)one.Type, (string?)one.Name, OutlookComSession.TryGetString(() => (string?)one.Address)));
                    }
                    finally
                    {
                        ComObjects.Release(recipient);
                    }
                }

                return read;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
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
