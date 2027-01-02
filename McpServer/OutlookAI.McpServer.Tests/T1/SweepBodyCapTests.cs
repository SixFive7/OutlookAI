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
/// The check of new mail brings the text of each mail over from the COM host, to look for the words of a search in it. One
/// answer is one frame of at most 64 MB, so the text is bounded where it is read from Outlook, and an answer too big to send is
/// never built.
/// <para>
/// Nobody is shown these texts, so a cut is not like the window of <c>read</c>, which the next call continues: a cut can hide a
/// word that is there. So each cut mail is marked as cut, and a search refuses for one that does not match and is not in the
/// index yet (<see cref="SearchAnswerOrRefusalTests"/>).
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
        // With the whole budget left, so that only the ceiling can have cut it.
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
        // A mail read after the budget is spent must not arrive with a text that looks complete.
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
        // Each character of other scripts crosses as six bytes, so a budget in characters would have to be set for those and would
        // cut ordinary Latin mail far too early.
        OutlookComSession.CapSweepBody(new string('a', 600), 600, out long latin, out bool latinCut);
        string? cjk = OutlookComSession.CapSweepBody(new string('漢', 600), 600, out long wide, out bool wideCut);

        Assert.False(latinCut);
        Assert.Equal(600, latin);
        Assert.True(wideCut);
        Assert.Equal(100, cjk!.Length);
        Assert.Equal(600, wide);
    }

    // ============================================ what the frame limit rests on

    [Fact]
    public void TheByteCeiling_IsNeverBelowWhatTheRealSerializerEmits()
    {
        // An estimate that is ever too low lets an answer be built that cannot be sent, so it is held to the encoder the pipe uses.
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

            // The two quotes around the text are not content.
            Assert.True(
                OutlookComSession.EncodedBodyByteCeiling(sample) >= encoded.Length - 2,
                $"ceiling {OutlookComSession.EncodedBodyByteCeiling(sample)} under-counted '{sample}' "
                + $"which encodes to {encoded.Length - 2} content bytes");
        }
    }

    [Fact]
    public void TheSweepBodyBudget_LeavesHalfTheFrameForEverythingElse()
    {
        // Core cannot see the pipe's limit, so this holds the two together. The other half of the frame is for what each mail has
        // besides its text: IDs, subject, sender and folder name.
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

        // No words are looked for, so there is nothing to say of the text of its attachments either.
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
        // The text the check of new mail cut must not be kept as the whole one.
        const string Whole = "the needle is in the part that was cut";
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice with a long text", body: "the needle is in the p", cut: true);
        world.ReadAs = (mail, _) => Detail(mail, inbox, Whole);
        using MailService service = world.Service();
        HitSummary hit = Assert.Single(service.Search(Request()).Hits);

        // The read that continues comes first: only a body_offset above 0 is answered from the cache. A read from 0 asks Outlook
        // and fills the cache, and would hide a cut text that stood there.
        ReadOutcome tail = service.Read(hit.Id!, maxBodyChars: 10, bodyOffset: 25);
        Assert.Equal(Whole.Substring(25, 10), tail.Body);
        Assert.Equal(Whole.Length, tail.BodyTotalChars);

        ReadOutcome read = service.Read(hit.Id!);

        Assert.Equal(Whole, read.Body);
        Assert.Equal(Whole.Length, read.BodyTotalChars);
        Assert.False(read.BodyTruncated);
    }

    // ============================================================ read's folder

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ReadPrintsItsFolder_AsTheOtherToolsDo_NamesJoinedBySlash_WithoutTheStoreOrOutlooksEscapes()
    {
        // Outlook's own FolderPath has the store's name, backslashes and Outlook's escapes. Every tool prints the names of the
        // folder joined by '/', and the store stands beside it.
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
        // A hit from the check of new mail or the walk of a conversation shows its folder as a hit from the index does. It shows
        // the folder's own name only where no path came with it.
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
        // The third: the display name of an ANSI PST is one character shorter than its root folder's, and the first part is
        // dropped all the same.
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
