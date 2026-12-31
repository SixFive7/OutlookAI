// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;

using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The mail bodies the check of new mail reads are bounded at the COM layer, so an answer too big to
/// send cannot be built in the first place - and a cut never passes for "no match".
/// <para>
/// THE DEFECT. One <c>SweepFoldersNewerThan</c> answer is ONE frame with a hard 64 MB
/// ceiling, <c>MailService</c> asks for it with <c>includeBodies: true</c>, and
/// <c>OutlookComSession.SnapshotBrief</c> took <c>item.Body</c> WHOLE. The caps that bound
/// body size - <c>BodyCharsDefault</c> and <c>BodyCharsCap</c> - live in <c>MailService</c>,
/// on the far side of that pipe, so they bounded what an agent sees and not what crosses.
/// The reachable path is a fast LOCAL store missing from the index, whose window falls back
/// to seven days: 4 folders x 200 items per store, full bodies, gathered fast enough to fit
/// the sweep's time budget.
/// </para>
/// <para>
/// WHY IT IS NOT AN ORDINARY TRUNCATION. These bodies are shown to nobody - they exist so
/// <c>FreshMerge.MatchesWords</c> can run over mail newer than the index frontier - so
/// cutting one is not like <c>read</c>'s windowing, which loses nothing because it pages. A
/// cut here can make a search MISS a real match. That is why the cut is measured per item,
/// why a search refuses for a cut mail that does not match and is not in the index yet
/// (<see cref="SearchAnswerOrRefusalTests"/>), and why nothing in this file lets a cut body pass as a whole one.
/// </para>
/// </summary>
public sealed class SweepBodyCapTests
{
    // ============================================================ the bound itself

    [Fact]
    public void ABodyInsideBothBounds_CrossesWhole_AndIsNotMarked()
    {
        string body = new string('a', 1000);

        string? kept = OutlookComSession.CapSweepBody(
            body, OutlookComSession.SweepBodyBytesBudget, out long spent, out bool truncated);

        Assert.Same(body, kept);
        Assert.False(truncated);
        Assert.Equal(1000, spent);
    }

    [Fact]
    public void ABodyPastThePerItemCeiling_IsCutAtIt_AndSaysSo()
    {
        // The ceiling, on its own, with the whole budget available - so nothing else can be
        // what cut it.
        string body = new string('a', OutlookComSession.SweepBodyCharsCap + 1);

        string? kept = OutlookComSession.CapSweepBody(
            body, OutlookComSession.SweepBodyBytesBudget, out long spent, out bool truncated);

        Assert.Equal(OutlookComSession.SweepBodyCharsCap, kept!.Length);
        Assert.True(truncated);
        Assert.Equal(OutlookComSession.SweepBodyCharsCap, spent);
    }

    [Fact]
    public void ABodyTheRemainingBudgetCannotPayFor_IsCutThere_AndSaysSo()
    {
        string body = new string('a', 5000);

        string? kept = OutlookComSession.CapSweepBody(body, 120, out long spent, out bool truncated);

        Assert.Equal(120, kept!.Length);
        Assert.True(truncated);
        Assert.Equal(120, spent);
    }

    [Fact]
    public void ABudgetThatEndsInsideAnEmoji_LeavesItOut()
    {
        string? kept = OutlookComSession.CapSweepBody("a\U0001F600", OutlookComSession.EncodedBodyByteCeiling("a\U0001F600") - 1, out _, out bool truncated);

        Assert.Equal("a", kept);
        Assert.True(truncated);
    }

    [Fact]
    public void AnExhaustedBudget_LeavesTheBodyEmptyRatherThanWhole()
    {
        // The failure this replaces: an item swept after the budget ran out must not arrive
        // carrying a body that reads as complete. Empty plus the flag is the honest shape.
        string? kept = OutlookComSession.CapSweepBody("anything", 0, out long spent, out bool truncated);

        Assert.Equal(string.Empty, kept);
        Assert.True(truncated);
        Assert.Equal(0, spent);
    }

    [Fact]
    public void ANullOrEmptyBody_SpendsNothing_AndIsNotACut()
    {
        Assert.Null(OutlookComSession.CapSweepBody(null, 1000, out long spentNull, out bool cutNull));
        Assert.Equal(0, spentNull);
        Assert.False(cutNull);

        Assert.Equal(string.Empty, OutlookComSession.CapSweepBody(string.Empty, 1000, out long spentEmpty, out bool cutEmpty));
        Assert.Equal(0, spentEmpty);
        Assert.False(cutEmpty);
    }

    [Fact]
    public void NonLatinText_CostsMorePerCharacter_WhichIsTheWholeReasonTheBudgetIsInBytes()
    {
        // A character budget would have to be set for this case and would then bite far too
        // early on ordinary Latin mail. In bytes, the same budget carries ~6x more Latin text
        // than CJK - which is right, because those frames really are that much bigger.
        OutlookComSession.CapSweepBody(new string('a', 600), 600, out long latin, out bool latinCut);
        string? cjk = OutlookComSession.CapSweepBody(new string('漢', 600), 600, out long wide, out bool wideCut);

        Assert.False(latinCut);
        Assert.Equal(600, latin);
        Assert.True(wideCut);
        Assert.Equal(100, cjk!.Length);
        Assert.Equal(600, wide);
    }

    // ============================================ the frame guarantee this all rests on

    [Fact]
    public void TheByteCeiling_IsNeverBelowWhatTheRealSerializerEmits()
    {
        // The whole safety argument is that the estimate cannot UNDER-count: an estimate that
        // is sometimes low is an estimate that lets an unsendable frame be built. Checked
        // against the actual encoder the pipe uses rather than against a belief about it.
        foreach (string sample in new[]
                 {
                     "plain ascii text 12345",
                     "quotes \" and backslash \\ and angle <brackets> & ampersand",
                     "control\r\n\tcharacters",
                     "accented eeee: éèêë",
                     "漢字 русский",
                     "astral 😀 emoji",
                     "'+`~!@#$%^*()-_=[]{};:,./?|",
                 })
        {
            byte[] encoded = JsonSerializer.SerializeToUtf8Bytes(sample, ComHostProtocol.Json);

            // Two bytes of the encoding are the opening and closing quotes, which are framing
            // rather than content - the ceiling measures content only.
            Assert.True(
                OutlookComSession.EncodedBodyByteCeiling(sample) >= encoded.Length - 2,
                $"ceiling {OutlookComSession.EncodedBodyByteCeiling(sample)} under-counted '{sample}' "
                + $"which encodes to {encoded.Length - 2} content bytes");
        }
    }

    [Fact]
    public void TheSweepBodyBudget_LeavesHalfTheFrameForEverythingElse()
    {
        // The cross-assembly invariant that makes the cap mean anything: Core cannot see the
        // pipe's constant, so the relationship is pinned by the one compilation that sees
        // both. Bodies take at most half the frame; the other half carries per-item EntryIDs,
        // StoreIDs, subjects, senders and folder names (~1-2 KB each, ~16 MB at the 8000 items
        // a folder-scoped sweep can reach), and what is left over is margin.
        Assert.Equal(ComHostProtocol.MaxFrameBytes, OutlookComSession.SweepBodyBytesBudget * 2);
    }

    // ================================================== what a cut costs a search

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(true)]
    [InlineData(false)]
    public void ACutBody_LeavesNoDoubt_WhereNoWordsAreLookedForInIt(bool subjectOnly)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a very long newsletter", cut: true, attachments: true);
        using MailService service = world.Service();

        SearchOutcome outcome = service.Search(
            subjectOnly ? new SearchRequest { Query = Word, SearchIn = SearchIn.SubjectOnly } : new SearchRequest { From = "bob@example.com" });

        Assert.Equal(!subjectOnly, Subjects(outcome).Contains("a very long newsletter"));
        Assert.Equal(1, outcome.Sweep!.ItemsBodyCapped);

        // Nor is there a word to say about the text of its attachments.
        Assert.Null(outcome.Advice);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnotherMailboxesCutMail_IsNoDoubtForThisOne()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of today");
        Folder other = world.DataFile("Archive").Holding(world, "Inbox", 1);
        world.Put(other, "a very long newsletter", cut: true);
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("newMailNotRead", "Archive"), (refusal.Reason, refusal.Store));

        SearchOutcome outcome = service.Search(Request(inbox.Mailbox.Id));
        Assert.Null(outcome.Sweep!.ItemsBodyCapped);
        Assert.Equal(new[] { "invoice of today" }, Subjects(outcome));
    }

    // ============================================================== the body cache

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ACutSweepBody_IsNeverServedAsAWholeBody_ByReadOrItsCache()
    {
        // THE BUG THIS FORBIDS, which would be worse than the one being fixed: a truncated
        // body cached as if it were whole. It is structurally absent - the cache is fed only
        // from ComItemDetail, on read's own path, and a ComMailBrief never reaches it - and
        // this pins the behaviour rather than the structure, because that is what a future
        // refactor would break.
        const string Whole = "the needle is in the part that was cut";
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice with a long text", body: "the needle is in the p", cut: true);
        world.ReadAs = (mail, _) => Detail(mail, inbox, Whole);
        using MailService service = world.Service();
        HitSummary hit = Assert.Single(service.Search(Request()).Hits);

        // THE CONTINUATION READ FIRST, and the order is the whole test. An offset-0 read
        // always goes to Outlook and refreshes the cache, so it would paper over a truncated
        // entry the sweep had left there; only body_offset > 0 is SERVED from the cache. A
        // sweep that cached its own cut body would answer this from 21 characters and hand
        // back an empty window over a body that is 38 characters long.
        ReadOutcome tail = service.Read(hit.Id!, maxBodyChars: 10, bodyOffset: 25);
        Assert.Equal(Whole.Substring(25, 10), tail.Body);
        Assert.Equal(Whole.Length, tail.BodyTotalChars);

        ReadOutcome read = service.Read(hit.Id!);

        Assert.Equal(Whole, read.Body);
        Assert.Equal(Whole.Length, read.BodyTotalChars);
        Assert.False(read.BodyTruncated);
    }

    // ============================================================ read's folder (2026-11-18)

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ReadPrintsItsFolder_AsTheOtherToolsDo_NamesJoinedBySlash_WithoutTheStoreOrOutlooksEscapes()
    {
        // Decided 2026-11-18 (option (a)): read printed Outlook's own FolderPath - the store's name, backslashes and
        // Outlook's escapes - where every other tool prints the folder's names joined by '/'. The store and its
        // storeId are beside it already.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of today");
        world.ReadAs = (mail, _) => Detail(mail, inbox, "text", "\\\\" + inbox.Mailbox.Name + "\\Inbox\\Projects\\a%2Fb 50%25");
        using MailService service = world.Service();

        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        ReadOutcome read = service.Read(hit.Id!);

        Assert.Equal("Inbox/Projects/a/b 50%", read.Folder);
        Assert.Equal(inbox.Mailbox.Name, read.Store);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ALiveHitPrintsItsFolder_AsAnIndexHitDoes_TheWholePath_AndItsOwnNameOnlyWhenThePathIsUnknown()
    {
        // Carried over from the Q99 follow-up (branch q99-name-encoding-followup): a hit found by the sweep or
        // the conversation walk printed only its folder's own name - "Projects" for mail an
        // index hit shows as "Inbox/Projects". The producer hands up the path its walk knows (or read's
        // reading of Outlook's FolderPath); a hit shows the folder's own name only when no path came with it.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Inbox/Projects/50% off", 0);
        Folder unknown = inbox.Mailbox.Holding(world, "Inbox/Projects/Somewhere", 0);
        unknown.PathUnknown = true;
        world.Put(projects, "invoice that was filed");
        world.Put(unknown, "invoice that is somewhere");
        using MailService service = world.Service();

        IReadOnlyList<HitSummary> hits = service.Search(Request(folderId: inbox.Id)).Hits;

        Assert.Equal("Inbox/Projects/50% off", Assert.Single(hits, h => h.Subject == "invoice that was filed").Folder);
        Assert.Equal("Somewhere", Assert.Single(hits, h => h.Subject == "invoice that is somewhere").Folder);
        Assert.All(hits, h => Assert.Equal("live", h.Source));
    }

    [Theory]
    [InlineData("\\\\alice@example.com\\Inbox", "alice@example.com", "Inbox")]
    [InlineData("\\\\alice@example.com", "alice@example.com", "")]
    [InlineData("\\\\Outlook Data File\\Inbox\\Sub", "Outlook Data Fil", "Inbox/Sub")]
    public void ReadsFolder_IsTheStoreRelativePath(string outlookFolderPath, string store, string expected)
    {
        // The third: an ANSI PST's display name is one character short of its root's (measured, Q92/Q99) - the
        // first segment is dropped all the same.
        Assert.Equal(expected, MailService.DescribeReadFolder(outlookFolderPath, store));
        Assert.Null(MailService.DescribeReadFolder(null, store));
    }

    // ===================================================================== fixtures

    private static ComItemDetail Detail(Mail mail, Folder folder, string body, string? folderPath = null)
    {
        return new ComItemDetail(
            entryId: mail.EntryId,
            storeDisplayName: folder.Mailbox.Name,
            folderPath: folderPath ?? "\\\\" + folder.Mailbox.Name + "\\" + folder.Path,
            itemClass: 43,
            subject: mail.Subject,
            senderName: "Bob",
            senderAddress: "bob@example.com",
            receivedTime: mail.ReceivedUtc,
            sentTime: mail.ReceivedUtc,
            recipients: Array.Empty<ComRecipientInfo>(),
            body: body,
            bodyTotalChars: body.Length,
            bodyOrigin: "text",
            attachments: Array.Empty<ComAttachmentInfo>(),
            sizeBytes: mail.Size,
            isRead: true,
            conversationId: null,
            internetMessageId: null,
            headers: null);
    }
}
