// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Mail that came in since Windows Search last looked is read from Outlook: what is not read whole is in doubt and never counted
/// as no match, and an answer says which text it did not search. Driven through the service over a <see cref="SearchWorld"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class NewMailSearchTests
{
    [Fact]
    public void NewMailThatWasNotReadWhole_AndDoesNotMatch_IsNotTakenForNoMatch()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", "Inbox", "a change"), (refused.Refusal.Reason, refused.Refusal.Folder, WaitsFor(refused.Refusal)));
        Assert.Contains("1 mail in 'Inbox' of 'alice@example.com' is not in the index yet", refused.Message, StringComparison.Ordinal);

        // Once the index holds it, the index has searched the whole of it, also while it does not hold another yet.
        world.Index(inbox, cut);
        using MailService later = world.Service();
        Assert.Empty(later.Search(Request()).Hits);
        world.Put(inbox, "a mail of this second");
        Assert.Empty(later.Search(Request()).Hits);

        // Cut and matching as far as it was read: a hit like any other.
        SearchWorld another = OneDataFile(out Folder second);
        another.Put(second, "invoice in a very long newsletter", cut: true);
        using MailService last = another.Service();
        Assert.Equal(new[] { "invoice in a very long newsletter" }, Subjects(last.Search(Request())));
    }

    /// <summary>
    /// Nobody could do anything about such a mail otherwise, and every search would refuse for as long as it counts as new. With
    /// <paramref name="besideALeftover"/> an entry of a mail that was deleted just now makes the numbers come out, and the repair finds it all the same.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ANewMailInDoubtThatWindowsSearchPassedOver_IsReadAgain_AndWhenThatDoesNotHelpItCanBeMoved(bool besideALeftover)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        if (besideALeftover)
        {
            world.Leftover(inbox, "a mail that was deleted just now", Noon);
        }

        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "a change"), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        world.Now += DifferenceWatch.AnnouncementTime;

        SearchRefusal asked = Refused(service).Refusal;
        Assert.Equal(("behind", "Inbox", "130 s to read again"), (asked.Reason, asked.Folder, WaitsFor(asked)));
        Assert.Equal(AddressOf(inbox, cut), Assert.Single(world.ReadAgain));
        world.Now += MailsReadAgain.Time;

        SearchRefusal unreadable = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", cut.Subject), (unreadable.Reason, Assert.Single(unreadable.Mails!).Subject));
        Assert.Equal((SearchFixNames.MoveUnreadableMail, inbox.Id), (unreadable.Repair!.Arguments["fix"], unreadable.Repair.Arguments["folder_id"]));

        // What the searches found out is not found out once more, so the yes is followed at once.
        SearchFixRequest move = new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id, UserDirection = "Move what cannot be read" };
        Assert.Equal("done", service.FixSearch(move).Status);
        Assert.Equal(new[] { cut.Subject }, inbox.Mailbox["Not searchable"].InOutlook.Select(m => m.Subject));
        Assert.Single(world.ReadAgain);
        Assert.Equal(SearchRefusalTexts.StandingApart(inbox.Mailbox.Name, 1), Assert.Single(service.Search(Request()).Advice!));
    }

    /// <summary>
    /// Whether a word begins behind the apostrophe goes by the language Windows takes the mail to be in, so the search waits for the
    /// index and says what that says, whichever way it goes. The index of this world finds a word in the subject and none in the text.
    /// </summary>
    [Theory]
    [InlineData("voici l'invoice", "text", true)]
    [InlineData("voici l\u2019invoice", "text", true)]
    [InlineData("a mail", "Mr O'invoice called", false)]
    [InlineData("a mail", "Mr O\u2019invoice called", false)]
    public void NewMailWithTheWordBehindAnApostrophe_WaitsForTheIndex_AndFollowsIt(string subject, string body, bool found)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail mail = world.Put(inbox, subject, body: body);
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", "Inbox", "a change"), (refused.Refusal.Reason, refused.Refusal.Folder, WaitsFor(refused.Refusal)));
        Assert.Contains("only the index can say whether it matches", refused.Message, StringComparison.Ordinal);

        world.Index(inbox, mail);
        using MailService later = world.Service();
        Assert.Equal(found ? new[] { subject } : Array.Empty<string>(), Subjects(later.Search(Request())));

        // The word by itself in the same mail is a hit at once.
        SearchWorld another = OneDataFile(out Folder second);
        another.Put(second, subject, body: body + " invoice");
        using MailService last = another.Service();
        Assert.Equal(new[] { subject }, Subjects(last.Search(Request())));
    }

    [Fact]
    public void AMailWithoutATimeThatWasNotReadWhole_IsRefusedFor_UntilTheIndexHasIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail notice = world.Put(inbox, "a long notice", cut: true, noTime: true);

        // An entry of the same subject and size that has a time is another mail's, and equal numbers do not say otherwise.
        Mail gone = world.Leftover(inbox, "a long notice");
        using MailService service = world.Service();
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        inbox.InIndex.Remove(gone);
        world.Index(inbox, notice);
        Assert.Empty(service.Search(Request()).Hits);
    }

    /// <summary>A mail can be very long. Its names are read once for the words and once for the recipient, whatever else is asked of it.</summary>
    [Fact]
    public void WhatWasReadOfAMail_IsComparedOnce()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        CountedList<string> recipients = new("Carol");
        world.Put(inbox, "the invoice", attachments: true, fields: new ComSearchFields(
            null, null, recipients, null, null, senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true,
            othersComplete: true));
        using MailService service = world.Service();
        SearchRequest request = Request();
        request.To = "carol";

        SearchOutcome outcome = service.Search(request);

        Assert.Equal("the invoice", Assert.Single(outcome.Hits).Subject);
        Assert.Contains(outcome.Advice!, text => text.Contains("attachment", StringComparison.Ordinal));
        Assert.Equal(2, recipients.TimesRead);
    }

    /// <summary>The entry from before the mail was moved out is known as left over and is no hit, so it does not say that the mail was searched.</summary>
    [Fact]
    public void ANewMailThatWasMovedOutAndBack_IsNotTakenForSearchedByItsOldEntry()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail moved = world.Put(inbox, "a very long newsletter", cut: true);
        world.Index(inbox, moved);
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request()).Hits);

        // It is moved out, and an entry too many makes the search look at the folder mail by mail.
        inbox.InOutlook.Remove(moved);
        world.Leftover(inbox, "another that is gone", Noon.AddDays(-2));
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(1, world.Times("mails"));

        // Back under another id: with what the check of new mail read, the numbers come out.
        Mail back = world.Put(inbox, moved.Subject, cut: true);
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        inbox.InIndex.Remove(moved);
        world.Index(inbox, back);
        Assert.Empty(service.Search(Request()).Hits);
    }

    /// <summary>New mail is read from the newest one in the index on, and a mail with a wrong date is not that.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMailWithADateToCome_DoesNotKeepNewMailFromBeingRead(bool oneMailbox)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "a mail with a wrong date", DateTime.UtcNow.AddYears(1));
        world.Put(inbox, "invoice that has just come in");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that has just come in" }, Subjects(service.Search(Request(oneMailbox ? inbox.Mailbox.Id : null))));
    }

    [Fact]
    public void WhereNewMailCouldNotBeRead_EqualNumbersAreNoAnswer()
    {
        // The index holds a draft as it was before its last edit, and no number shows that.
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        Mail offer = world.Put(drafts, "An offer", Noon.AddDays(-1), whole: "with an invoice");
        world.Index(drafts, offer);
        Edit(drafts, offer, "without it", Noon);
        Exception? failure = new TimeoutException("Outlook took longer than 20 seconds.");
        world.Before = (step, _) =>
        {
            if (step == "sweep" && failure != null)
            {
                throw failure;
            }
        };
        using MailService service = world.Service();
        SearchRefusedException refused = Refused(service);
        Assert.Equal(("newMailNotRead", null, OutlookNextSteps.LookAtIt), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.ByHand));
        Assert.Equal("nothing", WaitsFor(refused.Refusal));
        Assert.StartsWith(
            SearchRefusalTexts.Opening + "Outlook did not give the mail that came in or was changed just now. Outlook took longer than 20 seconds. "
                + OutlookNextSteps.LookAtIt,
            refused.Message, StringComparison.Ordinal);
        Assert.Empty(world.Searched);

        failure = new InvalidOperationException("Outlook gives no table of this folder.");
        refused = Refused(service);
        Assert.Equal(("newMailNotRead", null, "nothing, and time helps"), (refused.Refusal.Reason, refused.Refusal.ByHand, WaitsFor(refused.Refusal)));

        // A folder whose numbers do not come out is the better reason, and names itself.
        Mail came = world.Put(inbox, "invoice that has just come in");
        Assert.Equal(("behind", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));
        inbox.InOutlook.Remove(came);

        failure = null;
        Assert.Empty(service.Search(Request()).Hits);
    }

    [Fact]
    public void ASearchOfTheIndexAlone_IsRefusedForNewMail_ThatAnyOtherSearchReads()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "invoice of this minute");
        using MailService service = world.Service();

        Assert.Single(service.Search(Request()).Hits);
        SearchRequest indexOnly = Request();
        indexOnly.IndexOnly = true;
        Assert.Equal("behind", Refused(service, indexOnly).Refusal.Reason);
    }

    [Fact]
    public void NewMailWithAnAttachment_IsAnAnswer_ThatSaysWhichTextWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();

        Assert.Equal(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched. Windows Search has it in about 20 seconds.",
            Assert.Single(service.Search(Request()).Advice!));

        // A search without words is not about any text, and one of subjects not about this one.
        Assert.Null(service.Search(new SearchRequest { AfterUtc = Noon.AddDays(-1) }).Advice);
        Assert.Null(service.Search(new SearchRequest { Query = Word, SearchIn = SearchIn.SubjectOnly }).Advice);
    }

    /// <summary>
    /// The mail itself is read from Outlook for as long as no newer one is in the index, so no search refuses for it. Windows Search is asked to read it
    /// again all the same: without that, every answer would go on promising its attachment "in about 20 seconds".
    /// </summary>
    [Fact]
    public void NewMailWithAnAttachmentThatWindowsSearchPassedOver_IsReadAgain_AndTheAnswerSaysSo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail passedOver = world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        _ = service.Search(Request());
        world.Now += DifferenceWatch.AnnouncementTime;

        static string NotSearched(string mails, string passedOver) =>
            $"The text inside the attachments of {mails} that came in or changed just now was not searched. Windows Search passed over {passedOver} and was asked to read it again.";
        Assert.Equal(NotSearched("1 mail", "it"), Assert.Single(service.Search(Request()).Advice!));
        Assert.Equal(AddressOf(inbox, passedOver), Assert.Single(world.ReadAgain));

        // One that comes in after it has its own time, and nobody asks for the first one twice.
        Mail another = world.Put(inbox, "another with a document", attachments: true);
        Assert.Equal(NotSearched("2 mails", "1 of them"), Assert.Single(service.Search(Request()).Advice!));
        Assert.Single(world.ReadAgain);

        world.Index(inbox, passedOver);
        world.Index(inbox, another);
        Assert.Null(service.Search(Request()).Advice);
    }

    /// <summary>
    /// After its service was started Windows Search goes through everything for minutes and is asked for no mail meanwhile, and one with thousands of
    /// mails waiting takes many minutes. No answer names a time that is not known.
    /// </summary>
    [Theory]
    [InlineData(4, 0L, false)]
    [InlineData(5, 1350L, false)]
    [InlineData(5, 3L, true)]
    public void TheTextOfANewAttachment_IsPromisedInSeconds_OnlyWhereWindowsSearchComesToItByThen(int status, long waiting, bool soon)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        world.Windows = Idle();
        (world.Windows.Status, world.Windows.Waiting) = (status, waiting);
        using MailService service = world.Service();
        Assert.Equal(
            "The text inside the attachments of 1 mail that came in or changed just now was not searched. Windows Search has "
                + (soon ? "it in about 20 seconds." : "not taken it in yet, and does not say when it will."),
            Assert.Single(service.Search(Request()).Advice!));
        Assert.Empty(world.ReadAgain);
    }

    /// <summary>One it passed over and cannot be asked for, because an id as long as some on Exchange makes no address, is not promised either.</summary>
    [Fact]
    public void ANewMailThatCannotBeAskedFor_IsPromisedInSeconds_OnlyForThoseSeconds()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail document = world.Put(inbox, "a mail with a document", attachments: true);
        inbox.InOutlook[^1] = document with { EntryId = document.EntryId + "00000000" };
        using MailService service = world.Service();
        Assert.Contains("in about 20 seconds", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.EndsWith("Windows Search has not taken it in yet, and does not say when it will.", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);
        Assert.Empty(world.ReadAgain);
    }

    [Fact]
    public void AMailThatSomethingElseAskedForRulesOut_IsNotCountedAmongThoseWhoseAttachmentWasNotSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        foreach (SearchRequest request in new[]
        {
            new SearchRequest { From = "carol" }, new SearchRequest { To = "carol" }, new SearchRequest { AfterUtc = Noon.AddHours(1) },
            new SearchRequest { BeforeUtc = Noon }, new SearchRequest { UnreadOnly = true }, new SearchRequest { HasAttachments = false },
        })
        {
            request.Query = Word;
            Assert.Null(service.Search(request).Advice);
        }

        Assert.Single(service.Search(new SearchRequest { Query = Word, From = "bob", AfterUtc = Noon, HasAttachments = true }).Advice!);
    }

    [Fact]
    public void EqualNumbers_DoNotSayThatTheIndexHasReadTheMailThatJustCameIn()
    {
        // One mail was deleted and another came in, and Windows Search knows of neither.
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail gone = world.Leftover(inbox, "a mail that was deleted just now", Noon.AddDays(-3));
        Mail document = world.Put(inbox, "a mail with a document", attachments: true);
        using MailService service = world.Service();
        Assert.StartsWith("The text inside the attachments of 1 mail that came in or changed just now", Assert.Single(service.Search(Request()).Advice!), StringComparison.Ordinal);

        Mail alsoGone = world.Leftover(inbox, "another that was deleted", Noon.AddDays(-4));
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        Assert.Equal(("newMailNotRead", "Inbox"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));

        // Then it takes in all four.
        inbox.InIndex.Remove(gone);
        inbox.InIndex.Remove(alsoGone);
        world.Index(inbox, document);
        world.Index(inbox, cut);
        Assert.Null(service.Search(Request()).Advice);
    }

    [Fact]
    public void APeriodInTheSearch_DoesNotNarrowTheCheckOfNewMail()
    {
        // The numbers of a folder come out only with every mail the index lacks, whatever period is asked for.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice of June", Noon.AddDays(-20));
        world.Put(inbox, "invoice of this minute");
        using MailService service = world.Service();

        SearchRequest june = Request();
        june.BeforeUtc = Noon.AddDays(-10);
        Assert.Equal(new[] { "invoice of June" }, Subjects(service.Search(june)));
    }
}
