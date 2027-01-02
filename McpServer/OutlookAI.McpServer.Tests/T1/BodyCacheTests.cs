// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A long mail is read in parts with <c>body_offset</c>. The cache keeps its text, so that Outlook is asked for it once, and
/// the parts together are exactly the text.
/// </summary>
public sealed class BodyCacheTests
{
    [Fact]
    public void PutAndGet_RoundTrips_BodyAndOrigin()
    {
        BodyCache cache = new();

        cache.Put("AABB01", "hello body", "text");

        Assert.True(cache.TryGet("AABB01", out string body, out string origin));
        Assert.Equal("hello body", body);
        Assert.Equal("text", origin);
        Assert.True(cache.TryGet("aabb01", out _, out _));
    }

    [Fact]
    public void Get_Miss_ReturnsFalse()
    {
        BodyCache cache = new();

        Assert.False(cache.TryGet("DOESNOTEXIST", out string body, out string origin));
        Assert.Equal(string.Empty, body);
        Assert.Equal("none", origin);
    }

    [Fact]
    public void Put_RefreshesExistingEntry()
    {
        BodyCache cache = new();
        cache.Put("AA", "old", "text");

        cache.Put("AA", "new", "html-converted");

        Assert.True(cache.TryGet("AA", out string body, out string origin));
        Assert.Equal("new", body);
        Assert.Equal("html-converted", origin);
        Assert.Equal(1, cache.Count);
    }

    [Fact]
    public void EntryBound_EvictsOldestFirst_NeverTheJustInserted()
    {
        DateTime now = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        BodyCache cache = new(() => now);

        for (int i = 1; i <= BodyCache.MaxEntries + 2; i++)
        {
            cache.Put("ID" + i, "body" + i, "text");
            now = now.AddSeconds(1);
        }

        Assert.Equal(BodyCache.MaxEntries, cache.Count);
        Assert.False(cache.TryGet("ID1", out _, out _), "oldest entry must be evicted");
        Assert.False(cache.TryGet("ID2", out _, out _), "second-oldest entry must be evicted");
        Assert.True(cache.TryGet("ID" + (BodyCache.MaxEntries + 2), out _, out _), "newest entry must survive");
    }

    [Fact]
    public void CharBound_EvictsOthers_ButAlwaysKeepsTheNewGiant()
    {
        DateTime now = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        BodyCache cache = new(() => now);
        cache.Put("SMALL", "x", "text");
        now = now.AddSeconds(1);

        // A text larger than the whole limit is kept all the same: a very long mail is what the cache is for.
        string giant = new('g', BodyCache.MaxTotalChars + 1);
        cache.Put("GIANT", giant, "text");

        Assert.True(cache.TryGet("GIANT", out string body, out _));
        Assert.Equal(giant.Length, body.Length);
        Assert.False(cache.TryGet("SMALL", out _, out _));
        Assert.Equal(1, cache.Count);
    }

    [Fact]
    public void ExpiredEntry_IsMissAndEvicted()
    {
        DateTime now = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        BodyCache cache = new(() => now);
        cache.Put("AA", "body", "text");

        now = now.Add(BodyCache.TimeToLive).AddSeconds(1);

        Assert.False(cache.TryGet("AA", out _, out _));
        Assert.Equal(0, cache.Count);
    }

    [Fact]
    public void WithinTtl_EntryStillServes()
    {
        DateTime now = new(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        BodyCache cache = new(() => now);
        cache.Put("AA", "body", "text");

        now = now.Add(BodyCache.TimeToLive).AddSeconds(-1);

        Assert.True(cache.TryGet("AA", out _, out _));
    }

    [Fact]
    public void Invalidate_RemovesEntry()
    {
        BodyCache cache = new();
        cache.Put("AA", "body", "text");

        cache.Invalidate("AA");

        Assert.False(cache.TryGet("AA", out _, out _));
    }

    /// <summary>The later part of a draft that was changed would else be the end of the old text behind the beginning of the new one.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TheLaterPartOfADraftThatWasChanged_IsOfTheNewText(bool answers)
    {
        string id = new('A', 48);
        string text = new('o', 300);
        using MailService service = new(new DirectGateway(ForwardingSession.Create(
            (method, _) =>
            {
                switch (method.Name)
                {
                    case nameof(IOutlookSession.TryReadItem):
                        return Mail(id, text);
                    case nameof(IOutlookSession.TryUpdateDraft):
                        text = new string('n', 300);
                        return answers ? Updated(id) : throw new TimeoutException("Outlook did not respond.");
                    default:
                        return null;
                }
            },
            defaultsForTheRest: true)));

        Assert.Equal(new string('o', 200), service.Read(id, maxBodyChars: 200).Body);
        Assert.Equal(new string('o', 100), service.Read(id, maxBodyChars: 200, bodyOffset: 200).Body);
        if (answers)
        {
            _ = service.UpdateDraft(id, body: text);
        }
        else
        {
            Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(id, body: text));
        }

        Assert.Equal(new string('n', 100), service.Read(id, maxBodyChars: 200, bodyOffset: 200).Body);
    }

    /// <summary>HTML of now beside a text of some minutes ago would be two versions of one mail in one answer.</summary>
    [Fact]
    public void ALaterPartWithTheHtml_IsOfTheSameTextAsTheHtml()
    {
        string id = new('A', 48);
        string text = new('o', 300);
        using MailService service = Reading(html => Mail(id, text, html: html ? "<p>" + text + "</p>" : null));

        _ = service.Read(id, maxBodyChars: 200);
        text = new string('n', 300);

        ReadOutcome later = service.Read(id, maxBodyChars: 200, bodyOffset: 200, includeHtml: true);
        Assert.Equal(("<p>" + text + "</p>", new string('n', 100)), (later.BodyHtml, later.Body));
    }

    [Fact]
    public void OnceOutlookNoLongerGivesTheText_NoLaterPartComesFromWhatItGaveBefore()
    {
        string id = new('A', 48);
        bool readable = true;
        using MailService service = Reading(_ => Mail(id, readable ? new string('o', 300) : string.Empty, readable ? "text" : ComItemDetail.BodyUnreadable));

        _ = service.Read(id, maxBodyChars: 200);
        readable = false;
        Assert.Equal(ComItemDetail.BodyUnreadable, service.Read(id, maxBodyChars: 200).BodyOrigin);

        ReadOutcome later = service.Read(id, maxBodyChars: 200, bodyOffset: 200);
        Assert.Equal((ComItemDetail.BodyUnreadable, string.Empty), (later.BodyOrigin, later.Body));
    }

    /// <summary>The next part is asked with bodyOffset and the length of body, so the first part has one too.</summary>
    [Fact]
    public void APartOfAText_SaysWhereItBegins_AndAWholeTextDoesNot()
    {
        string id = new('A', 48);
        using MailService service = Reading(_ => Mail(id, new string('o', 300)));

        Assert.Equal(((int?)0, true), (service.Read(id, maxBodyChars: 200).BodyOffset, service.Read(id, maxBodyChars: 200).BodyTruncated));
        Assert.Equal(200, service.Read(id, maxBodyChars: 200, bodyOffset: 200).BodyOffset);
        Assert.Null(service.Read(id, maxBodyChars: 300).BodyOffset);
    }

    /// <summary>A read can have the old text in hand while the change goes through: what it then puts away is not what the mail says.</summary>
    [Fact]
    public void AReadThatBeganBeforeAChange_KeepsNothingOfTheOldText()
    {
        string id = new('A', 48);
        string text = new('o', 300);
        Action? meanwhile = null;
        using MailService service = new(new DirectGateway(ForwardingSession.Create(
            (method, _) =>
            {
                switch (method.Name)
                {
                    case nameof(IOutlookSession.TryReadItem):
                        ComItemDetail read = Mail(id, text);
                        Interlocked.Exchange(ref meanwhile, null)?.Invoke();
                        return read;
                    case nameof(IOutlookSession.TryUpdateDraft):
                        text = new string('n', 300);
                        return Updated(id);
                    default:
                        return null;
                }
            },
            defaultsForTheRest: true)));
        meanwhile = () => service.UpdateDraft(id, body: "new");

        Assert.Equal(new string('o', 200), service.Read(id, maxBodyChars: 200).Body);
        Assert.Equal(new string('n', 100), service.Read(id, maxBodyChars: 200, bodyOffset: 200).Body);
    }

    private static MailService Reading(Func<bool, ComItemDetail> read) => new(new DirectGateway(ForwardingSession.Create(
        (method, args) => method.Name == nameof(IOutlookSession.TryReadItem) ? read((bool)args![^1]!) : null, defaultsForTheRest: true)));

    private static ComItemDetail Mail(string id, string text, string origin = "text", string? html = null)
    {
        return new ComItemDetail(
            entryId: id, storeDisplayName: "Work", folderPath: "\\\\Work\\Drafts", itemClass: 43, subject: "A subject",
            senderName: null, senderAddress: null, receivedTime: null, sentTime: null, recipients: Array.Empty<ComRecipientInfo>(),
            body: text, bodyOrigin: origin, attachments: Array.Empty<ComAttachmentInfo>(),
            sizeBytes: null, isRead: true, conversationId: null, internetMessageId: null, headers: null, htmlBody: html);
    }

    private static ComDraftUpdateResult Updated(string id)
    {
        ComDraftInfo draft = new(
            id, "Work", "store-work", "Drafts", "folder-drafts", "A subject", "someone@example.com", "01CA", "conv-1",
            Array.Empty<ComRecipientInfo>(), "A subject");
        return new ComDraftUpdateResult(
            draft, new[] { "body" }, Array.Empty<string>(), Array.Empty<ComAttachmentInfo>(), Array.Empty<string>(),
            Array.Empty<string>(), Array.Empty<string>(), true, true, false, null, false, null, null);
    }

    // ------------------------------------------------------------------ window math

    [Fact]
    public void Window_AtStart_ReturnsPrefix_FlagsMore()
    {
        (int start, string window, bool more) = MailService.ComputeBodyWindow("0123456789", offset: 0, maxChars: 4);

        Assert.Equal(0, start);
        Assert.Equal("0123", window);
        Assert.True(more);
    }

    [Fact]
    public void Window_Continuation_TilesExactly()
    {
        string body = "0123456789";
        (int s1, string w1, bool m1) = MailService.ComputeBodyWindow(body, 0, 4);
        (int s2, string w2, bool m2) = MailService.ComputeBodyWindow(body, s1 + w1.Length, 4);
        (int s3, string w3, bool m3) = MailService.ComputeBodyWindow(body, s2 + w2.Length, 4);

        Assert.True(m1);
        Assert.True(m2);
        Assert.False(m3, "the final window must clear the has-more flag");
        Assert.Equal(body, w1 + w2 + w3);
        Assert.Equal(8, s3);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void Windows_OfAnySize_TileABody_AndNeverHoldHalfAnEmoji(int size)
    {
        const string body = "ab\U0001F600\U0001F601c\U0001F602";
        string read = string.Empty;
        bool more = true;
        while (more)
        {
            (int start, string window, more) = MailService.ComputeBodyWindow(body, read.Length, size);
            Assert.Equal(read.Length, start);
            Assert.NotEmpty(window);
            Assert.False(char.IsLowSurrogate(window[0]) || char.IsHighSurrogate(window[^1]), $"a window of {size} at {start} holds half an emoji");
            read += window;
        }

        Assert.Equal(body, read);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(10)]
    public void AWindowFromAnyOffset_BeginsWithAWholeEmoji_AndSaysWhere(int size)
    {
        const string body = "a\U0001F600b\U0001F601";
        for (int offset = 0; offset < body.Length; offset++)
        {
            (int start, string window, bool more) = MailService.ComputeBodyWindow(body, offset, size);

            Assert.Equal(offset is 2 or 5 ? offset - 1 : offset, start);
            Assert.Equal(body.Substring(start, window.Length), window);
            Assert.Equal(start + window.Length < body.Length, more);
            Assert.False(window.Length > 0 && (char.IsLowSurrogate(window[0]) || char.IsHighSurrogate(window[^1])), $"a window of {size} at {offset} holds half an emoji");
        }
    }

    [Fact]
    public void Window_OffsetBeyondEnd_EmptyNotMore()
    {
        (int start, string window, bool more) = MailService.ComputeBodyWindow("abc", offset: 99, maxChars: 10);

        Assert.Equal(3, start);
        Assert.Equal(string.Empty, window);
        Assert.False(more);
    }

    [Fact]
    public void Window_ZeroMaxChars_MetadataOnly_FlagsMoreWhenBodyExists()
    {
        (int start, string window, bool more) = MailService.ComputeBodyWindow("abc", offset: 0, maxChars: 0);

        Assert.Equal(0, start);
        Assert.Equal(string.Empty, window);
        Assert.True(more);
    }

    [Fact]
    public void Window_WholeBodyInOneWindow_NotMore()
    {
        (int start, string window, bool more) = MailService.ComputeBodyWindow("abc", offset: 0, maxChars: 3);

        Assert.Equal("abc", window);
        Assert.False(more);
    }

    [Fact]
    public void Window_NegativeInputs_AreClamped()
    {
        (int start, string window, bool more) = MailService.ComputeBodyWindow("abc", offset: -4, maxChars: -1);

        Assert.Equal(0, start);
        Assert.Equal(string.Empty, window);
        Assert.True(more);
    }
}
