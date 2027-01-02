// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Windows Search keeps entries of mail that is gone, and can be behind in dropping them. They are no hits, they stand in for no
/// mail that is missing, and a search reads the folder mail by mail once to tell which they are. Driven through the service over
/// a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class LeftoverIndexEntriesTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EntriesOfMailThatIsGone_AreNoHits_AndTheFolderIsReadMailByMailOnce(bool working)
    {
        // 59 entries where Outlook has 3 mails, and none of the 3 missing.
        SearchWorld world = OneDataFile(out Folder inbox, mails: 2);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-20));
        for (int i = 0; i < 56; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-3));
        }

        world.Windows = working ? Working() : Idle();
        using MailService service = world.Service();

        // Two hits asked for: the entries that are no hits take no place on the page.
        SearchOutcome first = service.Search(Request(top: 2));
        Assert.Equal(new[] { "invoice that is there" }, Subjects(first));
        Assert.False(first.Truncated);
        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
        Assert.Equal((1, 2), (world.Times("mails"), world.Times("entries")));
    }

    [Fact]
    public void AMailMissingBehindEntriesOfMailThatIsGone_IsFoundOut()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 2);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        for (int i = 0; i < 56; i++)
        {
            world.Leftover(inbox, "a mail that is gone");
        }

        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Refused(service);
        world.Now += MailsReadAgain.Time;

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", 3L, 2L), (refusal.Reason, refusal.InOutlook, refusal.InIndex));
        Assert.Equal("Damaged offer", Assert.Single(refusal.Mails!).Subject);

        // Looked at once by each of the three searches, and what is missing is looked for once more at the end of it.
        Assert.Equal(6, world.Times("mails"));
    }

    [Fact]
    public void EntriesWindowsSearchDropsLater_AreNotSubtractedAnyMore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        List<Mail> gone = Enumerable.Range(0, 3).Select(_ => world.Leftover(inbox, "invoice that is gone")).ToList();
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        inbox.InIndex.Remove(gone[0]);
        inbox.InIndex.Remove(gone[1]);
        Assert.Empty(service.Search(Request()).Hits);

        // Outlook's folder was read once, for the first search; the second asked the index alone which entries are left.
        Assert.Equal((1, 3), (world.Times("mails"), world.Times("entries")));

        // With the entries subtracted, a mail that goes missing is seen.
        inbox.InIndex.RemoveAll(m => m.Subject == "Old mail 1");
        Assert.Equal("behind", Refused(service).Refusal.Reason);
    }

    [Fact]
    public void AMailMissingBesideAnEntryOfOneThatIsGone_BecomesUnreadableToo_AlthoughTheTwoNumbersAreEqual()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Leftover(inbox, "a mail that is gone");
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        SearchRefusal first = Refused(service).Refusal;
        Assert.Equal(("behind", "a change"), (first.Reason, WaitsFor(first)));
        world.Now += TimeSpan.FromSeconds(30);
        SearchRefusal second = Refused(service).Refusal;
        Assert.Equal(("behind", "a change"), (second.Reason, WaitsFor(second)));
        world.Now += TimeSpan.FromSeconds(10);
        SearchRefusal third = Refused(service).Refusal;
        Assert.Equal(("behind", "130 s to read again"), (third.Reason, WaitsFor(third)));
        world.Now += MailsReadAgain.Time;
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", "Damaged offer"), (refusal.Reason, Assert.Single(refusal.Mails!).Subject));
    }

    [Fact]
    public void AFolderOnlyTheIndexKnows_HasNoHits()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder gone = inbox.Mailbox.Holding(world, "Deleted long ago", 0);
        gone.OutlookHasIt = false;
        world.Leftover(gone, "invoice in a folder that is gone", Noon);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-20));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request(top: 1))));
        Assert.Equal(0, world.Times("mails"));
    }

    [Fact]
    public void ManyMoreEntriesThanAPage_DoNotHideAMail_AndMoreThanOneSearchGoesThroughIsRefused()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        for (int i = 0; i < 400; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-2));
        }

        world.PutIndexed(inbox, "invoice behind them", Noon.AddDays(-20));
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice behind them" }, Subjects(service.Search(Request(top: 5))));

        for (int i = 0; i < OutlookAI.Core.IndexSearch.WsSqlBuilder.MaxTop; i++)
        {
            world.Leftover(inbox, "invoice that is gone", Noon.AddDays(-2));
        }

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("tooManyToSift", "nothing"), (refusal.Reason, WaitsFor(refusal)));
    }
}
