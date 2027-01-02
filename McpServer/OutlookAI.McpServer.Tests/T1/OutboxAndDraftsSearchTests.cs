// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Outbox and Drafts, where equal numbers prove nothing: a mail leaves as another comes, and a draft changes while its entry
/// stays. A search reads both from Outlook, and its answer says what it did not read. Driven through the service over a
/// <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class OutboxAndDraftsSearchTests
{
    [Fact]
    public void AMailInTheOutbox_IsFound_WhetherWindowsSearchTookItInOrNot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Mail waiting = world.Put(outbox, "invoice waiting to be sent", Noon.AddDays(-12));
        for (int look = 0; look < 2; look++)
        {
            // Once the index holds it as well it is still one hit, and Outlook's: equal numbers do not show what the index holds.
            using MailService service = world.Service();
            SearchOutcome answer = service.Search(Request());
            Assert.Equal(new[] { ("live", "invoice waiting to be sent") }, answer.Hits.Select(h => (h.Source, h.Subject!)));
            Assert.Equal(SearchRefusalTexts.WaitingInTheOutbox, Assert.Single(answer.Advice!));
            world.Index(outbox, waiting);
        }

        Assert.Equal((0, 0), (world.Times("entries"), world.Times("open")));
    }

    [Fact]
    public void AMailInTheOutboxThatWasNotReadWhole_NeverMakesASearchRefuse_AndTheAnswerSaysHowFarItWasSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Mail waiting = world.Put(outbox, "a long mail with delayed delivery", whole: "a long text with the invoice at its end");
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        using MailService service = world.Service();
        const string Said = "Of the mail waiting in the Outbox to be sent, 1 mail was searched by subject, names and at most the beginning of the text.";
        for (int look = 0; look < 2; look++)
        {
            SearchOutcome answer = service.Search(Request());
            Assert.Equal(new[] { "invoice one" }, Subjects(answer));
            Assert.Equal(Said, Assert.Single(answer.Advice!));

            // Windows Search took it in: what the index holds of the Outbox is no hit, since it can be an older state of it.
            world.Index(outbox, waiting);
        }

        // A search that needs no text of it says nothing, and one of the folder itself answers as well.
        Assert.Null(service.Search(new SearchRequest { StoreId = inbox.Mailbox.Id, Top = 25 }).Advice!.SingleOrDefault(a => a == Said));
        Assert.Equal(Said, Assert.Single(service.Search(Request(folderId: outbox.Id)).Advice!));
        Assert.Equal((0, 0, 0), (world.Times("entries"), world.Times("open"), world.Times("mails")));

        // It is not among what is compared, so that outlook_health says what a search does.
        Assert.Equal(("complete", 1, 6L, 6L), service.CheckSearch().Mailboxes!.Select(m => (m.Verdict, m.FoldersCompared, m.InOutlook, m.InIndex)).Single());
    }

    [Theory]
    [InlineData("the index alone")]
    [InlineData("Outlook does not give the folder")]
    public void AMailInTheOutboxThatWasNotReadAtAll_IsCountedInTheAnswer(string why)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        world.Index(outbox, world.Put(outbox, "invoice one, waiting"));
        world.Put(outbox, "invoice two, waiting");
        SearchRequest request = Request();
        request.IndexOnly = why == "the index alone";
        outbox.NotGiven = why == "Outlook does not give the folder";
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(request);
        Assert.Empty(answer.Hits);
        Assert.Contains("Of the mail waiting in the Outbox to be sent, 2 mails were not searched.", answer.Advice!);
    }

    [Fact]
    public void AnOutboxOfWhichOutlookGivesNoNumber_IsSaidNotToHaveBeenSearched_UnlessItsMailWasRead()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        world.Put(outbox, "a mail that waits");
        outbox.CountNotGiven = true;
        using MailService service = world.Service();
        Assert.Null(service.Search(Request()).Advice);

        outbox.NotGiven = true;
        Assert.Equal(
            "Mail waiting in the Outbox to be sent may be missing from this answer: Outlook did not give all of that folder, nor how many mails it holds.",
            Assert.Single(service.Search(Request()).Advice!));
    }

    [Fact]
    public void DraftsThatOutlookDidNotGive_AreSearchedAsTheIndexHasThem_AndTheAnswerSaysSo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-1), whole: "with an invoice");
        world.Index(drafts, offer);
        Edit(drafts, offer, "without it", Noon);
        Folder others = world.DataFile("Archive").Holding(world, "Drafts", 1);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        // An edit changes no number, so nothing else would tell that this goes by an old text.
        drafts.NotGiven = true;
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "An offer" }, Subjects(answer));
        Assert.Equal(
            "Outlook did not give the drafts in 'alice@example.com' for this search. They were searched as Windows Search last read them, so a change "
                + "that was made in one after that is not found.",
            Assert.Single(answer.Advice!));

        // One sentence for all of them, and none for a mailbox that was not asked for.
        others.NotGiven = true;
        Assert.Contains("the drafts in 'alice@example.com' and 'Archive' for", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        drafts.NotGiven = false;
        Assert.Null(service.Search(Request(inbox.Mailbox.Id)).Advice);
    }

    [Fact]
    public void MoreMailInTheOutboxThanASearchReads_IsSearchedAsFarAsItWasRead_AndTheAnswerSaysHowManyWereNot()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        for (int i = 0; i < OutlookComSession.WholeFolderCap + 2; i++)
        {
            world.Put(outbox, i == 0 ? "invoice of a mailing" : "a mailing", Noon.AddSeconds(-i));
        }

        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice of a mailing" }, Subjects(answer));
        Assert.Contains("Of the mail waiting in the Outbox to be sent, 2 mails were not searched.", answer.Advice!);
    }

    [Fact]
    public void AMailThatLeavesTheOutboxWhileTheSearchLooks_IsNotCountedAsOneThatWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder outbox = inbox.Mailbox.Holding(world, "Outbox", 0);
        Folder sent = inbox.Mailbox.Holding(world, "Sent Items", 0);
        Mail mail = world.Put(outbox, "invoice on its way");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                outbox.InOutlook.Clear();
                sent.InOutlook.Add(mail);
            }
        };
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("invoice on its way", "Sent Items") }, answer.Hits.Select(h => (h.Subject!, h.Folder!)));
        Assert.Null(answer.Advice);
    }

    [Fact]
    public void ADraftThatIsAsManyAsTheOneThatWasSent_IsFound_AndTheOneThatWasSentIsNot()
    {
        // One was sent and another made: the index holds one draft, Outlook holds one draft, and they are two.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Leftover(drafts, "invoice that was sent", Noon.AddMinutes(-1));
        world.Put(drafts, "invoice that was just written");
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice that was just written" }, Subjects(service.Search(Request())));

        // Its beginning does not hold the word: it is opened, and it alone.
        SearchWorld another = OneDataFile(out Folder second);
        drafts = second.Mailbox.Holding(another, "Drafts", 0);
        another.PutIndexed(drafts, "an old draft", Noon.AddDays(-3));
        another.Leftover(drafts, "invoice that was sent", Noon.AddMinutes(-1));
        another.Put(drafts, "a draft", whole: "a long text with the invoice at its end");
        using MailService later = another.Service();
        Assert.Equal(new[] { "a draft" }, Subjects(later.Search(Request())));
        Assert.Equal(new[] { "a draft" }, another.Opened);
    }

    [Theory]
    [InlineData("a text with the invoice in it", "a text without it", 0)]
    [InlineData("a text without it", "a text with the invoice in it", 1)]
    public void ADraftThatWasChanged_IsSearchedByItsTextOfNow(string before, string now, int hits)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail first = world.Put(drafts, "Offer", Noon.AddMinutes(-9), whole: before);
        world.Index(drafts, first);
        SearchWorld.Edit(drafts, first, now, Noon);
        using MailService service = world.Service();
        Assert.Equal(hits, service.Search(Request()).Hits.Count);
        Assert.Equal(new[] { "Offer" }, world.Opened);
    }

    /// <summary>An entry between two drafts that are alike goes with both by its time, and can be that of one at most.</summary>
    [Theory]
    [InlineData(0, 0)]
    [InlineData(0, 2)]
    [InlineData(2, 0)]
    [InlineData(2, 2)]
    public void OneEntry_IsNotTakenForTwoDraftsAlike(int firstChangedAfter, int withTheWordChangedAfter)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        foreach (int second in new[] { firstChangedAfter, 2 - firstChangedAfter })
        {
            Mail draft = world.Put(drafts, "Offer", Noon.AddHours(-9));
            Edit(drafts, draft, second == withTheWordChangedAfter ? "a text with the invoice in it" : "a text without it", Noon.AddSeconds(second));
        }

        world.Index(drafts, drafts.InOutlook[0] with { ChangedUtc = Noon.AddSeconds(1), Whole = "an older text" });
        using MailService service = world.Service();

        Assert.Single(service.Search(Request()).Hits);
        Assert.Equal(2, world.Opened.Count);
    }

    [Fact]
    public void ADraftTheIndexHoldsAsItIs_IsNotOpened_AndIsOneHit()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Index(drafts, world.Put(drafts, "Offer", Noon.AddDays(-3), whole: "a text with the invoice in it"));
        world.Index(drafts, world.Put(drafts, "Another offer", Noon.AddDays(-4), whole: "a text without it"));
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("index", "Offer") }, answer.Hits.Select(h => (h.Source, h.Subject!)));
        Assert.Null(answer.Advice);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));

        // A search without words needs no text: neither the index's list nor a draft is read.
        Assert.Equal(2, service.Search(new SearchRequest { FolderId = drafts.Id, Top = 25 }).Hits.Count);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WhetherADraftIsInAPeriod_GoesByWhenItWasMade_WhateverElseIsInTheFolder(bool besideALongOne)
    {
        // A draft in doubt has the index answer for the others of its folder, which files a draft under the day it was made.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "invoice for the offer", Noon.AddDays(-30)) with { ChangedUtc = Noon.AddDays(-1) };
        drafts.InOutlook[0] = offer;
        world.Index(drafts, offer);
        if (besideALongOne)
        {
            world.Index(drafts, world.Put(drafts, "a long one", Noon.AddDays(-30), whole: "a long text without it"));
        }

        using MailService service = world.Service();
        HitSummary[] In(DateTime after, DateTime before) =>
            service.Search(new SearchRequest { Query = SearchWorld.Word, AfterUtc = after, BeforeUtc = before, Top = 25 }).Hits.ToArray();
        Assert.Empty(In(Noon.AddDays(-2), Noon));
        HitSummary hit = Assert.Single(In(Noon.AddDays(-31), Noon.AddDays(-29)));
        Assert.Equal(("invoice for the offer", Noon.AddDays(-30)), (hit.Subject, hit.ReceivedUtc));
    }

    [Fact]
    public void AWordInTheAttachmentOfADraft_IsFoundWhereTheIndexHoldsTheDraftAsItIs()
    {
        // Outlook gives no text of an attachment, so only the index's own hit finds this draft, and it counts because the index holds
        // the draft as it is now. Nothing is in doubt, and nothing is opened.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "Offer", Noon.AddDays(-20), attachments: true);
        world.Index(drafts, offer);
        drafts.AttachmentsInIndex.Add(new AttachmentText(offer, "terms.pdf", "document"));
        using MailService service = world.Service();
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { ("index", "terms.pdf") }, answer.Hits.Select(h => (h.Source, h.AttachmentFileName!)));
        Assert.Null(answer.Advice);
        Assert.Equal((1, 0), (world.Times("entries"), world.Times("open")));

        // Changed since: what the index has of it is old, so its attachment is no hit, and the answer says that it was not searched.
        drafts.InOutlook[0] = offer with { ChangedUtc = Noon };
        answer = service.Search(Request());
        Assert.Empty(answer.Hits);
        Assert.Equal(SearchRefusalTexts.AttachmentTextNotSearched(1), Assert.Single(answer.Advice!));
    }

    [Fact]
    public void DraftsWithNothingInDoubtAndNoAttachment_CostNoList()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.PutIndexed(drafts, "Offer with an invoice", Noon.AddDays(-20));
        world.PutIndexed(drafts, "Another offer", Noon.AddDays(-21));
        using MailService service = world.Service();
        Assert.Equal(new[] { "Offer with an invoice" }, Subjects(service.Search(Request())));
        Assert.Equal((0, 0), (world.Times("entries"), world.Times("open")));
    }

    [Fact]
    public void MoreDraftsThanASearchOpens_WaitForWindowsSearch_AndThenGoByWhatItHas()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        List<Mail> made = Enumerable.Range(0, MailService.MostDraftsOpened + 1)
            .Select(i => world.Put(drafts, "Offer " + i, Noon.AddMinutes(-i), whole: i == 0 ? "with the invoice" : "without it")).ToList();
        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "Drafts"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        // The index has taken them in, and as they were before a change it does not know of.
        made.ForEach(m => world.Index(drafts, m with { ReceivedUtc = m.ReceivedUtc.AddHours(-1) }));
        Assert.Equal("newMailNotRead", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "Offer 0" }, Subjects(answer));
        Assert.Equal(
            "26 mails in 'Drafts' of 'alice@example.com' were searched as Windows Search last read them, and have changed since: a word that was written "
                + "in them after that is not found.",
            Assert.Single(answer.Advice!));
        Assert.Empty(world.Opened);

        // One fewer, and all of them are opened.
        drafts.InOutlook.RemoveAt(1);
        using MailService another = world.Service();
        Assert.Null(another.Search(Request()).Advice);
        Assert.Equal(MailService.MostDraftsOpened, world.Opened.Count);
    }

    /// <summary>Such a difference is no draft that came or went, so it is not waited for either while Windows Search has work of its own.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WhereOutlooksNumberOfDraftsAndItsListDifferForGood_TheSearchAnswersOnceAChangeHadItsTime(bool working)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        drafts.CountedAndNotListed = 1;
        world.Put(drafts, "an invoice to be sent");
        world.Windows = working ? Working() : Idle();
        using MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);

        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(new[] { "an invoice to be sent" }, Subjects(service.Search(Request())));
    }

    [Fact]
    public void ADraftThatGoesWhileTheSearchLooks_IsNoHit()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Put(drafts, "invoice that is just being sent");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                drafts.InOutlook.Clear();
            }
        };
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(2, world.Times("sweep"));
    }

    [Fact]
    public void ADraftThatComesRightAfterDraftsWasReadEmpty_IsFound_AlthoughAnOldEntryStandsForIt()
    {
        // The index still holds a draft that was sent, so one draft and one entry: only what was read there tells them apart.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        world.Leftover(drafts, "a draft that was sent");
        world.Before = (step, nth) =>
        {
            if (step == "folders" && nth == 1)
            {
                world.Put(drafts, "invoice that is just being written");
            }
        };
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice that is just being written" }, Subjects(service.Search(Request())));
        Assert.Equal(2, world.Times("sweep"));
    }

    [Fact]
    public void AnAttachmentOfADraft_IsSaidNotToHaveBeenSearched_OnlyWhereTheDraftChangedSinceTheIndexReadIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-20), attachments: true);
        world.Index(drafts, offer);
        using MailService service = world.Service();
        Assert.Null(service.Search(Request()).Advice);

        drafts.InOutlook[0] = offer with { ReceivedUtc = Noon };
        Assert.StartsWith(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched.",
            Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);

        // To whom it is, Drafts shows by name alone. It is opened for that, and is to somebody else.
        static ComSearchFields ToDave(bool known) => new(
            null, null, new[] { "Dave" }, known ? new[] { "dave@example.com" } : null, null, senderAddressesKnown: true, recipientsComplete: true,
            recipientAddressesKnown: known, attachmentsComplete: known, othersComplete: true);
        drafts.InOutlook[0] = offer with { ReceivedUtc = Noon, Fields = ToDave(known: false), WholeFields = ToDave(known: true) };
        Assert.Null(service.Search(new SearchRequest { Query = Word, To = "erin@example.com" }).Advice);
        Assert.Equal(new[] { "An offer" }, world.Opened);
    }
}
