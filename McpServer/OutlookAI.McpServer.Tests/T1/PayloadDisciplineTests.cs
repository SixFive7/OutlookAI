// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every limit on what a tool answers, so that none changes unseen, and the lists that are cut at one and say so, such as
/// recipients and attachments.
/// </summary>
public sealed class PayloadDisciplineTests
{
    [Fact]
    public void Caps_ArePinned()
    {
        // Search hits: small pages, so that an agent asks again and is not flooded.
        Assert.Equal(100, MailService.SearchTopCap);
        Assert.Equal(25, MailService.SearchTopDefault);
        Assert.Equal(1000, MailService.SnippetCharsCap);
        Assert.Equal(200, MailService.SnippetCharsDefault);

        Assert.Equal(200, MailService.ThreadTopCap);
        Assert.Equal(50, MailService.ThreadTopDefault);

        Assert.Equal(500_000, MailService.BodyCharsCap);
        Assert.Equal(20_000, MailService.BodyCharsDefault);
        Assert.Equal(100_000, MailService.HtmlCharsDefault);
        Assert.True(MailService.HtmlCharsDefault <= MailService.BodyCharsCap, "the HTML budget may not exceed the hard body cap");
        Assert.Equal(256, MailService.HeaderCharsMin);
        Assert.Equal(65_536, MailService.HeaderCharsCap);
        Assert.Equal(8_192, MailService.HeaderCharsDefault);

        Assert.Equal(100, MailService.RecipientsCap);
        Assert.Equal(100, MailService.AttachmentsCap);

        // A page of list_folders, and an answer of the contact tools.
        Assert.Equal(50_000, MailService.ContactAnswerChars);
        Assert.Equal(10_000, MailService.FolderWalkAbsoluteCap);

        // The second bound of the walk itself; the answer names either one when it is reached.
        Assert.Equal(64, OutlookComSession.FolderWalkDepthGuard);

        // The texts read keeps to cut its next pages from.
        Assert.Equal(8, BodyCache.MaxEntries);
        Assert.Equal(8_000_000, BodyCache.MaxTotalChars);
        Assert.Equal(TimeSpan.FromMinutes(15), BodyCache.TimeToLive);

        // The list of folders the check of new mail read makes a narrow search clear; it is no list for every search to carry.
        Assert.Equal(12, MailService.SweptFolderListCap);
        Assert.Equal(40, OutlookComSession.MaxScopedSweepFolders);

        // The kinds of item the "not ordinary mail" advice names before it breaks off. Every hit has its own itemClass beside it.
        Assert.Equal(4, MailService.NonMailClassAdviceCap);

        // How many mails the check of new mail reads in one folder: more costs more calls to Outlook, and fewer hides mail that
        // has just come in.
        Assert.Equal(200, MailService.SweepPerFolderCap);

        // The two limits on the texts of the check of new mail hold where Outlook is read, so they bound what goes through the
        // pipe to the server. Higher makes its frames larger; lower leaves more new mail of which a search cannot say whether it
        // matches.
        Assert.Equal(500_000, OutlookComSession.SweepBodyCharsCap);
        Assert.Equal(32L * 1024 * 1024, OutlookComSession.SweepBodyBytesBudget);

        // No text of the check is longer than read gives of one mail. The two are constants of their own, so that the code that
        // talks to Outlook does not depend on the services above it.
        Assert.Equal(MailService.BodyCharsCap, OutlookComSession.SweepBodyCharsCap);

        Assert.Equal(255, MailService.SubjectCharsCap);

        // The longest query Outlook's search box takes.
        Assert.Equal(256, MailService.ShowSearchQueryCharsCap);

        // How far back the check of new mail looks where the index holds nothing of a mailbox. What is older shows in the count,
        // and the search is refused for it: shorter makes such a mailbox refuse sooner after its first mail.
        Assert.Equal(TimeSpan.FromDays(7), MailService.EmptyIndexSweepWindow);

        // From when on outlook_health calls the index's newest mail old.
        Assert.Equal(30, MailService.StaleIndexNoticeMinutes);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(5000, "snippet_chars=5000 was reduced to 1000")]
    [InlineData(-20, "snippet_chars=-20 was raised to 0")]
    [InlineData(200, null)]
    public void ASnippetLengthOutsideItsRange_IsReported(int asked, string? said)
    {
        SearchRequest request = SearchWorld.Request();
        request.SnippetChars = asked;
        using MailService service = SearchWorld.OneDataFile(out _).Service();

        IReadOnlyList<string>? advice = service.Search(request).Advice;

        Assert.Equal(said != null, advice?.Any(a => a.Contains(said ?? "snippet_chars", StringComparison.Ordinal)) == true);
    }

    [Fact]
    public void SweepCoverage_DefaultFolderSet_IsPinnedAndSelfDescribing()
    {
        // Where a search of more than one folder looks for new mail: the four folders mail comes into by itself, and the two that
        // are read whole because no number of mails shows what the index holds of them. Every further folder costs about 10 ms in
        // each mailbox, and the text agents read has to name exactly these.
        Assert.Equal(
            new[] { "inbox", "sent", "deleted", "junk", "outbox", "drafts" },
            OutlookComSession.DefaultSweepFolderKinds);

        Assert.Equal(
            "default folders (Inbox, Sent Items, Deleted Items, Junk Email, Outbox, Drafts)",
            MailService.DefaultSweepScopeDescription);
    }

    [Fact]
    public void PageFolders_UnderCap_SinglePage_WithTotal()
    {
        var walk = MakeFolders(7);

        FoldersOutcome outcome = MailService.PageFolders(walk, offset: 0);

        Assert.Equal(7, outcome.FolderTotal);
        Assert.False(outcome.Truncated);
        Assert.Null(outcome.NextOffset);
        Assert.Null(outcome.Offset);
        Assert.Equal(7, outcome.Stores.Sum(s => s.Folders.Count));
    }

    [Fact]
    public void PageFolders_OfALargeTree_ComesInPagesThatAnAppTakesWhole()
    {
        // The ids of an Exchange mailbox are the longest there are, and the quotes and the letters of other languages in a path are
        // written in more characters than they have.
        const string Store = "shared@example.com";
        ComStoreDetail[] stores = { new(Store, "store-shared", 1, true, rootFolderEntryId: TestFolders.RootEntryId(Store)) };
        var walk = new ComFolderTree(Enumerable.Range(1, 1000).Select(i =>
        {
            string path = $"Projects & \"plans\"/Caf\u00E9 {i:D4}";
            return new ComFolderInfo(Store, path, path, 12_345, 1_234, TestFolders.SharedFolderEntryId(Store, path, asOutlookGivesIt: true));
        }).ToList());

        List<string> paths = new();
        int pages = 0;
        for (int? offset = 0; offset != null; pages++)
        {
            FoldersOutcome page = MailService.PageFolders(walk, offset.Value, stores);
            int chars = JsonSerializer.Serialize(page, OutlookTools.Json).Length;
            Assert.InRange(chars, page.NextOffset == null ? 1 : MailService.ContactAnswerChars / 2, MailService.ContactAnswerChars);
            Assert.Equal(1000, page.FolderTotal);
            Assert.Equal(page.NextOffset != null, page.Truncated);
            Assert.Equal(offset == 0 ? null : offset, page.Offset);
            Assert.All(page.Stores.SelectMany(s => s.Folders), f => Assert.NotNull(f.FolderId));
            paths.AddRange(page.Stores.SelectMany(s => s.Folders).Select(f => f.Path));
            offset = page.NextOffset;
        }

        // The pages together are the walk, no folder lost or repeated.
        Assert.Equal(walk.Folders.Select(f => f.Path), paths);
        Assert.InRange(pages, 3, 10);
    }

    /// <summary>However long the path of one folder is, a page has it, or the pages would never end.</summary>
    [Fact]
    public void PageFolders_GivesAFolderThatFillsAPageAlone()
    {
        var walk = new ComFolderTree(Enumerable.Range(1, 3).Select(i => new ComFolderInfo("Store A", new string('x', 60_000) + i, "x", i, 0)).ToList());
        FoldersOutcome outcome = MailService.PageFolders(walk, offset: 1);
        Assert.EndsWith("2", Assert.Single(Assert.Single(outcome.Stores).Folders).Path, StringComparison.Ordinal);
        Assert.Equal(2, outcome.NextOffset);
    }

    [Fact]
    public void PageFolders_OffsetBeyondEnd_ReturnsEmptyNotTruncated()
    {
        var walk = MakeFolders(5);

        FoldersOutcome outcome = MailService.PageFolders(walk, offset: 99);

        Assert.Empty(outcome.Stores);
        Assert.Equal(5, outcome.FolderTotal);
        Assert.False(outcome.Truncated);
        Assert.Null(outcome.NextOffset);
        Assert.Equal(99, outcome.Offset);
    }

    [Fact]
    public void PageFolders_NegativeOffset_IsClampedToZero()
    {
        var walk = MakeFolders(2);

        FoldersOutcome outcome = MailService.PageFolders(walk, offset: -5);

        Assert.Equal(2, outcome.Stores.Sum(s => s.Folders.Count));
        Assert.Null(outcome.Offset);
    }

    /// <summary>
    /// A walk of <paramref name="count"/> folders that lost nothing: no limit reached and no mailbox without a name. What one
    /// that did lose something says is <c>FolderWalkReportingTests</c>'s.
    /// </summary>
    private static ComFolderTree MakeFolders(int count)
    {
        var list = new List<ComFolderInfo>(count);
        for (int i = 1; i <= count; i++)
        {
            // Two stores, so that a page can end inside one.
            string store = i <= count / 2 ? "Store A" : "Store B";
            list.Add(new ComFolderInfo(store, $"F{i:D5}", $"F{i:D5}", i, 0));
        }

        return new ComFolderTree(list);
    }

    [Fact]
    public void SearchRequest_Defaults_AreCompact()
    {
        SearchRequest request = new();

        Assert.Equal(MailService.SearchTopDefault, request.Top);
        Assert.Equal(MailService.SnippetCharsDefault, request.SnippetChars);
        // No tool has a switch to leave out the check of new mail; this one is for tests.
        Assert.False(request.IndexOnly);
        Assert.True(request.IncludeAttachmentHits);
    }

    [Fact]
    public void CapRecipients_UnderCap_ReturnsAll_NotTruncated()
    {
        var recipients = MakeRecipients(3);

        var views = MailService.CapRecipients(recipients, out int total, out bool truncated);

        Assert.Equal(3, views.Count);
        Assert.Equal(3, total);
        Assert.False(truncated);
        Assert.Equal("to", views[0].Kind);
        Assert.Equal("r1@example.com", views[0].Address);
    }

    [Fact]
    public void CapRecipients_OverCap_CapsWithHasMore()
    {
        var recipients = MakeRecipients(MailService.RecipientsCap + 57);

        var views = MailService.CapRecipients(recipients, out int total, out bool truncated);

        Assert.Equal(MailService.RecipientsCap, views.Count);
        Assert.Equal(MailService.RecipientsCap + 57, total);
        Assert.True(truncated);
        Assert.Equal("r1@example.com", views[0].Address);
        Assert.Equal($"r{MailService.RecipientsCap}@example.com", views[^1].Address);
    }

    [Fact]
    public void CapRecipients_ExactlyCap_NotTruncated()
    {
        var recipients = MakeRecipients(MailService.RecipientsCap);

        var views = MailService.CapRecipients(recipients, out int total, out bool truncated);

        Assert.Equal(MailService.RecipientsCap, views.Count);
        Assert.Equal(MailService.RecipientsCap, total);
        Assert.False(truncated);
    }

    [Fact]
    public void CapAttachments_OverCap_CapsAndKeepsOriginalIndexes()
    {
        var attachments = new List<ComAttachmentInfo>();
        for (int i = 1; i <= MailService.AttachmentsCap + 5; i++)
        {
            attachments.Add(new ComAttachmentInfo(i, $"file{i}.txt", i * 10));
        }

        var views = MailService.CapAttachments(attachments, out int total, out bool truncated);

        Assert.Equal(MailService.AttachmentsCap, views.Count);
        Assert.Equal(MailService.AttachmentsCap + 5, total);
        Assert.True(truncated);
        // The numbers are those of the mail itself, so save_attachment reaches an attachment the list left out.
        Assert.Equal(1, views[0].Index);
        Assert.Equal(MailService.AttachmentsCap, views[^1].Index);
    }

    [Fact]
    public void CapAttachments_UnderCap_ReturnsAll_NotTruncated()
    {
        var attachments = new List<ComAttachmentInfo> { new(1, "a.pdf", 100), new(2, "b.pdf", null) };

        var views = MailService.CapAttachments(attachments, out int total, out bool truncated);

        Assert.Equal(2, views.Count);
        Assert.Equal(2, total);
        Assert.False(truncated);
        Assert.Null(views[1].SizeBytes);
    }

    private static List<ComRecipientInfo> MakeRecipients(int count)
    {
        var list = new List<ComRecipientInfo>(count);
        for (int i = 1; i <= count; i++)
        {
            list.Add(new ComRecipientInfo("to", $"Recipient {i}", $"r{i}@example.com"));
        }

        return list;
    }
}
