// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Windows Search passes over a mail when the helper that reads it crashes or hangs. A mail that is not in the index although
/// Windows Search is done is read again before it is called one that cannot be read.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ReadAgainTests
{
    private static readonly int Time = (int)MailsReadAgain.Time.TotalSeconds;

    /// <summary>What a search waits for that has asked for a mail just now.</summary>
    private const string ToReadAgain = "130 s to read again";

    /// <summary>An Inbox of five mails and one the index lacks, for as long as a difference has to stand.</summary>
    private static MailService Standing(SearchWorld world, Folder inbox, out Mail damaged)
    {
        damaged = world.Put(inbox, "Damaged invoice", Noon.AddDays(-9));
        MailService service = world.Service();
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        Assert.Empty(world.ReadAgain);
        world.Now += DifferenceWatch.AnnouncementTime;
        return service;
    }

    [Fact]
    public void AMailThatWasPassedOver_IsReadAgainOnce_AndCalledUnreadableOnlyWhenThatDoesNotHelp()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = Standing(world, inbox, out Mail damaged);

        SearchRefusedException asked = Refused(service);
        Assert.Equal(("behind", "Inbox", ToReadAgain), (asked.Refusal.Reason, asked.Refusal.Folder, WaitsFor(asked.Refusal)));
        Assert.Contains(
            "Windows Search passed over 1 mail in 'Inbox' of 'alice@example.com' although it says it is done, and OutlookAI has asked it to read it again.",
            asked.Message, StringComparison.Ordinal);
        Assert.Equal((null, null), (asked.Refusal.Repair, asked.Refusal.LeaveOut));
        Assert.Equal(AddressOf(inbox, damaged), Assert.Single(world.ReadAgain));

        world.Now += TimeSpan.FromSeconds(Time - 1);
        Assert.Equal(("behind", "1 s to read again"), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        world.Now += TimeSpan.FromSeconds(1);

        SearchRefusal unreadable = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", SearchFixNames.MoveUnreadableMail), (unreadable.Reason, (string)unreadable.Repair!.Arguments["fix"]));
        world.Now += TimeSpan.FromHours(1);
        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        Assert.Single(world.ReadAgain);
    }

    /// <summary>
    /// A mailbox that was left out of Windows Search and taken in again stays out of the index, whatever is asked for. To call
    /// its mails unreadable would be to offer to move a whole mailbox aside.
    /// </summary>
    [Theory]
    [InlineData(0, 1, "It lacks 1 mail, and holds none.")]
    [InlineData(0, 11, "It lacks 11 mails, and holds none.")]
    [InlineData(5, 1200, "It lacks 1,200 mails, and holds 5.")]
    public void AMailboxTheIndexLost_IsBroughtBackByARestartOrARebuild_AndItsMailsAreNotMoved(int held, int missing, string says)
    {
        SearchWorld world = OneDataFile(out Folder inbox, held);
        for (int i = 0; i < missing; i++)
        {
            world.Put(inbox, "a mail the index lost", Noon.AddDays(-9).AddMinutes(-i));
        }

        using MailService service = world.Service();
        world.StaysOut(service);

        SearchRefusedException lost = Refused(service);
        Assert.Equal(("notInTheIndex", null), (lost.Refusal.Reason, lost.Refusal.Repair));
        Assert.Equal((false, null), (lost.Refusal.TimeHelps, lost.Refusal.Mails));
        Assert.Contains(
            "Most mail of 'alice@example.com' is missing from the index. " + says + " Windows Search has nothing more to do, so that does not change by itself. "
                + SearchRefusalTexts.RestartFirst, lost.Message, StringComparison.Ordinal);
        Assert.Equal(SearchFixNames.LeaveMailboxOut, lost.Refusal.LeaveOut!.Arguments["fix"]);

        // Nor does the repair move them when it is called all the same.
        SearchFixRefusedException notMoved = Assert.Throws<SearchFixRefusedException>(
            () => service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id, UserDirection = "Move them all." }));
        Assert.Equal("notInTheIndex", notMoved.Reason);
        Assert.Equal(held + missing, inbox.InOutlook.Count);
    }

    /// <summary>
    /// As few as can be named, or fewer than the index has of a mailbox it holds: those can be mails that Windows Search cannot
    /// read.
    /// </summary>
    [Theory]
    [InlineData(1, 10)]
    [InlineData(12, 12)]
    public void AFewMailsOrTheSmallerPart_AreCalledUnreadable(int held, int missing)
    {
        SearchWorld world = OneDataFile(out Folder inbox, held);
        for (int i = 0; i < missing; i++)
        {
            world.Put(inbox, "Damaged offer", Noon.AddDays(-9).AddMinutes(-i));
        }

        using MailService service = world.Service();
        world.StaysOut(service);
        Assert.Equal(("unreadableMails", missing), (Refused(service).Refusal.Reason, Refused(service).Refusal.MailsInAll));
    }

    /// <summary>
    /// After a rebuild Windows Search can take in a large mailbox first. The mails of a small one behind it are not unreadable,
    /// however long ago they were asked for, and no search offers to move them. The numbers that wait are of a mailbox of
    /// 160,000 mails.
    /// </summary>
    [Theory]
    [InlineData(0, 41, "notInTheIndex")]
    [InlineData(12, 3, "unreadableMails")]
    public void BehindAMailboxThatIsBeingTakenIn_NoMailIsCalledUnreadable_AndItsTimeBeginsAfterThat(int held, int missing, string idle)
    {
        SearchWorld world = OneDataFile(out Folder inbox, held);
        for (int i = 0; i < missing; i++)
        {
            world.Put(inbox, "a mail behind many", Noon.AddDays(-9).AddMinutes(-i));
        }

        using MailService service = world.Service();
        world.StaysOut(service);
        Assert.Equal(idle, Refused(service).Refusal.Reason);
        long takenIn = 100;
        foreach (long waiting in new[] { 51_729, 141_032, MailsReadAgain.MostOtherWork + 1 })
        {
            world.Windows = new WindowsSearchReading { Status = 5, Waiting = waiting, ItemsInIndex = ++takenIn };
            world.Now += MailsReadAgain.TimeBesideOtherWork;
            SearchRefusal behind = Refused(service).Refusal;
            Assert.Equal(("behind", missing + " to take in", null, null), (behind.Reason, WaitsFor(behind), behind.Repair, behind.LeaveOut));
        }

        int asked = world.ReadAgain.Count;
        world.Windows = Working(MailsReadAgain.MostOtherWork);
        Assert.Equal(("behind", ToReadAgain), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        Assert.Equal(asked + missing, world.ReadAgain.Count);
        world.Windows = Working(waiting: 900);
        world.Now += MailsReadAgain.TimeBesideOtherWork;

        // Of a mailbox that is missing altogether no mail is called unreadable then either: Windows Search has not come to it.
        SearchRefusal after = Refused(service).Refusal;
        Assert.Equal((idle, held == 0), (after.Reason, after.TimeHelps));
        Assert.Equal(held == 0, after.Repair == null);
    }

    /// <summary>
    /// Otherwise, on a PC that is busy all day, one such mail keeps every search from answering, and no repair is named.
    /// </summary>
    [Fact]
    public void WhileWindowsSearchHasOtherWork_AMailIsReadAgainToo_AndHasTheTimeOfThatWork()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Windows = Working();
        Mail damaged = world.Put(inbox, "Damaged invoice", Noon.AddDays(-9));
        using MailService service = world.Service();
        Assert.Equal(("behind", "1 to take in", 0), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal), world.ReadAgain.Count));
        world.Now += DifferenceWatch.AnnouncementTime;

        SearchRefusedException asked = Refused(service);
        Assert.Equal(("behind", "Inbox", ToReadAgain), (asked.Refusal.Reason, asked.Refusal.Folder, WaitsFor(asked.Refusal)));
        Assert.Contains(
            "Windows Search passed over 1 mail in 'Inbox' of 'alice@example.com', or is late with it, and OutlookAI has asked it to read it again.",
            asked.Message, StringComparison.Ordinal);
        Assert.Equal(AddressOf(inbox, damaged), Assert.Single(world.ReadAgain));
        world.Now += MailsReadAgain.Time;

        SearchRefusedException late = Refused(service);
        Assert.Equal(("behind", "nothing, and time helps", null), (late.Refusal.Reason, WaitsFor(late.Refusal), late.Refusal.Repair));
        Assert.Contains(" What is still missing in 18 minutes counts as mail that Windows Search cannot read. ", late.Message, StringComparison.Ordinal);
        world.Now += MailsReadAgain.TimeBesideOtherWork - MailsReadAgain.Time;
        world.Windows = Working(waiting: 900);

        SearchRefusal unreadable = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", SearchFixNames.MoveUnreadableMail), (unreadable.Reason, (string)unreadable.Repair!.Arguments["fix"]));
        Assert.Single(world.ReadAgain);
    }

    /// <summary>A second reading is known to bring a mail in only from a Windows Search that has nothing else to do.</summary>
    [Fact]
    public void AMailThatWasAskedForBesideOtherWork_IsAskedForOnceMoreWhenThatIsDone()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Windows = Working();
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        world.StaysOut(service);
        Assert.Single(world.ReadAgain);

        world.Windows = Idle();
        SearchRefusal again = Refused(service).Refusal;
        Assert.Equal(("behind", ToReadAgain, 2), (again.Reason, WaitsFor(again), world.ReadAgain.Count));
        world.Now += MailsReadAgain.Time;
        Assert.Equal(("unreadableMails", 2), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
    }

    /// <summary>An index that is being built lacks what it has not come to, and there is nothing wrong with that mail.</summary>
    [Theory]
    [InlineData(3, 1)]
    [InlineData(5, SearchPatience.FewMails + 1)]
    public void WhileTheIndexIsBeingBuilt_NoMailIsLookedForOrAskedFor(int status, int missing)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Windows = new WindowsSearchReading { Status = status, Waiting = 1350, ItemsInIndex = 100 };
        for (int i = 0; i < missing; i++)
        {
            world.Put(inbox, "a mail it has not come to", Noon.AddDays(-9).AddMinutes(-i));
        }

        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", missing + " to take in"), (refusal.Reason, WaitsFor(refusal)));
        Assert.Equal((0, 0), (world.ReadAgain.Count, world.Times("mails")));
    }

    [Fact]
    public void AMailMissingFromALargeFolder_IsLookedUpBesideTheSearch_AlsoWhileWindowsSearchHasOtherWork()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Windows = Working();
        Mail damaged = world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        Queue<Action> beside = new();
        service.Looker.Start = beside.Enqueue;
        service.MostMailsLookedAt = 5;
        Assert.Equal("1 to take in", WaitsFor(Refused(service).Refusal));
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(("beingLookedAt", 1), (Refused(service).Refusal.Reason, beside.Count));
        beside.Dequeue()();

        Assert.Equal(("behind", ToReadAgain), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        Assert.Equal(AddressOf(inbox, damaged), Assert.Single(world.ReadAgain));
    }

    [Fact]
    public void AMailThatComesBack_IsFound_AndMissingOnceMoreItIsAskedForOnceMore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = Standing(world, inbox, out Mail damaged);
        Refused(service);
        world.Now += TimeSpan.FromSeconds(3);
        world.Index(inbox, damaged);
        Assert.Equal(new[] { "Damaged invoice" }, Subjects(service.Search(Request())));

        inbox.InIndex.Remove(damaged);
        world.StaysOut(service);
        Assert.Equal(("unreadableMails", 2), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
    }

    [Fact]
    public void WhatWindowsSearchDoesNotTake_IsNotWaitedFor_AndTheNextSearchTriesItAgain()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.TakesReadAgain = false;
        using MailService service = Standing(world, inbox, out _);

        Assert.Equal(("unreadableMails", 1), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
        world.TakesReadAgain = true;
        Assert.Equal(("behind", ToReadAgain), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));
        Assert.Equal(2, world.ReadAgain.Count);
    }

    /// <summary>
    /// A question to Windows Search that another search waits for in vain keeps this one from being asked. A mail that nobody asked for has no time
    /// that runs, and none is offered to be moved for it.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMailThatCouldNotBeAskedFor_IsAskedForByTheNextSearch_AndHasItsTimeFromThenOn(bool isNew)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a very long newsletter", isNew ? Noon : Noon.AddDays(-9), cut: isNew);
        using MailService service = world.Service();
        Assert.Equal(isNew ? "newMailNotRead" : "behind", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;
        TaskCompletionSource another = new();
        world.Before = (step, _) =>
        {
            // After Windows Search said that it is done, and before it is asked for the mail.
            if (step == (isNew ? "entries" : "mails") && !another.Task.IsCompleted)
            {
                service.LateQuestions.Keep(another.Task, Stopwatch.StartNew());
            }
        };

        // For older mail a search looks once more before it refuses, and that look is told that Windows Search does not answer.
        SearchRefusal notAsked = Refused(service).Refusal;
        Assert.Equal(
            isNew ? ("behind", "a change", null) : ("windowsSearchDoesNotAnswer", "nothing, and time helps", null),
            (notAsked.Reason, WaitsFor(notAsked), notAsked.Repair));
        Assert.Empty(world.ReadAgain);

        another.SetResult();
        world.Now += MailsReadAgain.Time;
        SearchRefusal asked = Refused(service).Refusal;
        Assert.Equal(("behind", ToReadAgain, null, 1), (asked.Reason, WaitsFor(asked), asked.Repair, world.ReadAgain.Count));
        world.Now += MailsReadAgain.Time;
        Assert.Equal(("unreadableMails", 1), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
    }

    /// <summary>In an Exchange account an id can be longer, and nobody can make the mail's address in the index of it.</summary>
    [Fact]
    public void AMailWhoseAddressIsNotKnown_IsNotWaitedFor()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail other = world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        inbox.InOutlook[^1] = other with { EntryId = other.EntryId + "00000000" };
        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;

        Assert.Equal(("unreadableMails", 0), (Refused(service).Refusal.Reason, world.ReadAgain.Count));
    }

    [Fact]
    public void AMailThatComesInWhileAnotherIsReadAgain_HasItsOwnTime()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = Standing(world, inbox, out Mail damaged);
        Refused(service);
        world.Now += TimeSpan.FromSeconds(Time - 20);
        Mail second = world.Put(inbox, "Damaged offer", Noon.AddDays(-8));
        Assert.Equal("behind", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;

        // The first one's time is over and the second is asked for now: neither is unreadable before the second had its time.
        SearchRefusal both = Refused(service).Refusal;
        Assert.Equal(("behind", ToReadAgain, null), (both.Reason, WaitsFor(both), both.Repair));
        Assert.Equal(new[] { AddressOf(inbox, damaged), AddressOf(inbox, second) }, world.ReadAgain);
        world.Now += MailsReadAgain.Time;
        Assert.Equal(("unreadableMails", 2), (Refused(service).Refusal.Reason, Refused(service).Refusal.MailsInAll));
    }

    [Fact]
    public void AFolderOfWhichTheIndexHasNothing_IsAskedForByTheWayItWritesAddresses()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder offers = inbox.Mailbox.Holding(world, "Inbox/Offers", 0);
        Mail only = world.Put(offers, "Damaged offer", Noon.AddDays(-9));
        using MailService service = world.Service();
        Refused(service);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal(("behind", "Inbox/Offers"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Folder));
        Assert.Equal(AddressOf(offers, only), Assert.Single(world.ReadAgain));
    }

    /// <summary>A '/' in a folder's own name is written %2F there, and the one between two folders is not, whichever folder was asked for.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData("Offers/2026")]
    [InlineData("Offers/2026/50% off")]
    public void AFolderWithASlashInItsName_IsAskedForByTheAddressOfThatName(string? searched)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder offers = inbox.Mailbox.Holding(world, "Offers/2026", 1, names: new[] { "Offers/2026" });
        Folder below = inbox.Mailbox.Holding(world, "Offers/2026/50% off", 0, names: new[] { "Offers/2026", "50% off" });
        Mail only = world.Put(below, "Damaged offer", Noon.AddDays(-9));
        SearchRequest request = Request(folderId: searched == null ? null : new[] { offers, below }.Single(f => f.Path == searched).Id);
        using MailService service = world.Service();
        Refused(service, request);
        world.Now += DifferenceWatch.AnnouncementTime;
        Assert.Equal("behind", Refused(service, request).Refusal.Reason);
        Assert.Equal(AddressOf(below, only), Assert.Single(world.ReadAgain));
        Assert.Contains("/0/Offers%2F2026/50%25 off/", AddressOf(below, only), StringComparison.Ordinal);
    }

    /// <summary>A draft is never moved, because it would not be sent any more: to be read again is all that helps it.</summary>
    [Fact]
    public void ManyDraftsTheIndexLacks_AreReadAgainToo_AndNoMoveIsOffered()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        drafts.HoldsMailToSend = true;
        List<Mail> made = Enumerable.Range(0, MailService.MostDraftsOpened + 1)
            .Select(i => world.Put(drafts, "Offer " + i, Noon.AddMinutes(-i), whole: i == 0 ? "with the invoice" : "without it")).ToList();
        using MailService service = world.Service();
        Assert.Equal("newMailNotRead", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;

        SearchRefusal asked = Refused(service).Refusal;
        Assert.Equal(("behind", "Drafts", ToReadAgain), (asked.Reason, asked.Folder, WaitsFor(asked)));
        Assert.Equal(made.Select(m => AddressOf(drafts, m)).Order(StringComparer.Ordinal), world.ReadAgain.Order(StringComparer.Ordinal));
        world.Now += MailsReadAgain.Time;
        SearchRefusal still = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", null, made.Count), (still.Reason, still.Repair, world.ReadAgain.Count));

        // And where it did help, the search goes by what the index has.
        made.ForEach(m => world.Index(drafts, m));
        Assert.Equal(new[] { "Offer 0" }, Subjects(service.Search(Request())));
    }

    /// <summary>Otherwise they would be waited for in vain for as long as Windows Search has anything to do.</summary>
    [Fact]
    public void ManyDraftsInDoubt_AreReadAgainWhileWindowsSearchHasOtherWorkToo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Windows = Working();
        Folder drafts = inbox.Mailbox.Holding(world, "Drafts", 0);
        drafts.HoldsMailToSend = true;
        List<Mail> made = Enumerable.Range(0, MailService.MostDraftsOpened + 1)
            .Select(i => world.Put(drafts, "Offer " + i, Noon.AddMinutes(-i), whole: i == 0 ? "with the invoice" : "without it")).ToList();
        using MailService service = world.Service();
        Assert.Equal("newMailNotRead", Refused(service).Refusal.Reason);
        world.Now += DifferenceWatch.AnnouncementTime;

        SearchRefusal asked = Refused(service).Refusal;
        Assert.Equal(("behind", "Drafts", ToReadAgain, made.Count), (asked.Reason, asked.Folder, WaitsFor(asked), world.ReadAgain.Count));
        world.Now += MailsReadAgain.Time;
        Assert.Equal(("behind", "nothing, and time helps"), (Refused(service).Refusal.Reason, WaitsFor(Refused(service).Refusal)));

        made.ForEach(m => world.Index(drafts, m));
        Assert.Equal(new[] { "Offer 0" }, Subjects(service.Search(Request())));
    }

    /// <summary>The move is the second step: the repair goes by the same standing as the search, and moves nothing before.</summary>
    [Fact]
    public void WhileAMailIsReadAgain_TheRepairMovesNothing()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = Standing(world, inbox, out Mail damaged);

        SearchFixRequest move = new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id, UserDirection = "Move what cannot be read" };
        SearchFixRefusedException refused = Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(move));
        Assert.Equal(("behind", 0), (refused.Reason, world.Times("move")));
        Assert.Contains("OutlookAI has asked it to read it again", refused.Message, StringComparison.Ordinal);

        // It asked itself, so nobody has to search first.
        Assert.Equal(AddressOf(inbox, damaged), Assert.Single(world.ReadAgain));
        world.Now += MailsReadAgain.Time;
        Assert.Equal("done", service.FixSearch(move).Status);
    }

    [Fact]
    public void AMailWindowsSearchReadsAfterTheMove_IsFoundWhereItWasMovedTo_AndNothingIsSaidOfIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = Standing(world, inbox, out _);
        Refused(service);
        world.Now += MailsReadAgain.Time;
        SearchFixRequest move = new() { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id, UserDirection = "Move what cannot be read" };
        Assert.Equal("done", service.FixSearch(move).Status);
        Folder aside = inbox.Mailbox["Not searchable"];
        Assert.Equal(SearchRefusalTexts.StandingApart(inbox.Mailbox.Name, 1), Assert.Single(service.Search(Request()).Advice!));

        world.Index(aside, Assert.Single(aside.InOutlook));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(("Damaged invoice", "Not searchable"), (Assert.Single(answer.Hits).Subject, answer.Hits[0].Folder));
        Assert.Null(answer.Advice);
    }

    // ================================================================ what is remembered of it

    [Fact]
    public void ASearchThatComesWhileTheQuestionIsUnderWay_DoesNotAskItToo()
    {
        MailsReadAgain readAgain = new();
        MissingMailView[] mails = { new() { EntryId = "AA", IndexUrl = "mapi16:/a" }, new() { EntryId = "BB", IndexUrl = "mapi16:/b" }, new() { EntryId = "CC" } };
        List<string> asked = new();
        IReadOnlyList<bool> Ask(IReadOnlyList<string> urls)
        {
            asked.AddRange(urls);
            readAgain.Ask(mails, _ => Noon, 1, true, Noon, _ => throw new InvalidOperationException("Asked twice."));
            return urls.Select(u => u == "mapi16:/a").ToList();
        }

        readAgain.Ask(mails, _ => Noon, 1, true, Noon, Ask);

        Assert.Equal(new[] { "mapi16:/a", "mapi16:/b" }, asked);
        Assert.Equal((Noon, null, null), (readAgain.AskedUtc(mails, 1), readAgain.AskedUtc(mails.Skip(1), 1), readAgain.AskedUtc(mails, 2)));
        Assert.Equal(Time, readAgain.SecondsLeft(mails, 1, Noon));
        Assert.Equal(1, readAgain.SecondsLeft(mails, 1, Noon.AddSeconds(Time - 0.5)));
        Assert.Null(readAgain.SecondsLeft(mails, 1, Noon.AddSeconds(Time)));
    }

    // ================================================================ the address

    private const string Uid = "101112131415161718191A1B1C1D1E1F";
    private const string Folder1 = "mapi16://{S-1-5-21-1}/alice@example.com($1a2b)/0/Inbox";

    private static string Id(string nid, string flags = "00000000") => flags + Uid + nid;

    private static IndexFolderRow EntryOf(string id, string folder = Folder1)
    {
        Assert.True(EntryIdCodec.TryEncodeMessageEntryId(id, out string? tail));
        return new IndexFolderRow("Offer", 100, null, null, folder + "/" + tail);
    }

    [Fact]
    public void TheAddressOfAMailWithoutAnEntry_IsTheFolderOfTheOthersWithItsOwnId()
    {
        string held = Id("24010000");
        string missing = Id("44010000");
        Func<string, string?> address = MissingMails.AddressesIn(new[] { held }, new[] { EntryOf(held) }, "mapi16://written/otherwise");
        Assert.Equal(EntryOf(missing).ItemUrl, address(missing));
        Assert.True(EntryIdCodec.TryDecodeMessageEntryId(address(missing)!.Split('/')[^1], out DecodedEntryId? decoded));
        Assert.Equal(missing, decoded!.EntryIdHex);
        Assert.Null(address(missing + "00"));
    }

    /// <summary>
    /// The four bytes in front of the id are Windows Search's own: EF 00 00 00 in Microsoft's example, zeros in the index of
    /// a test machine. Any of them has to do, or no address comes out for a mail beside others.
    /// </summary>
    [Theory]
    [InlineData(0xEF, 0x00, 0x00, 0x00)]
    [InlineData(0xEF, 0x01, 0x02, 0x03)]
    [InlineData(0x00, 0x00, 0x00, 0x00)]
    public void WhatTheIndexWritesInFrontOfAnId_DoesNotMatter(params int[] front)
    {
        string held = Id("24010000"), missing = Id("44010000");
        string tail = EntryIdCodec.EncodeBytes(front.Select(b => (byte)b).Concat(Convert.FromHexString(held).Skip(front.Length)).ToArray());
        IndexFolderRow[] entries = { EntryOf(Id("84010000")), new("Offer", 100, null, null, Folder1 + "/" + tail) };
        Assert.Equal(EntryOf(missing).ItemUrl, MissingMails.AddressesIn(new[] { held }, entries, null)(missing));
    }

    /// <summary>Outlook gives a mail one id and the index files it under another: then no address made from Outlook's is right.</summary>
    [Fact]
    public void WhereTheIndexFilesMailUnderOtherIds_NoAddressIsMade()
    {
        string held = Id("24010000");
        Assert.Null(MissingMails.AddressesIn(new[] { held }, new[] { EntryOf(Id("84010000")) }, Folder1)(Id("44010000")));
    }

    [Fact]
    public void WhereTheIndexHasNothingOfAFolder_ItsAddressIsMade_ForAnIdOfADataFileAlone()
    {
        Func<string, string?> address = MissingMails.AddressesIn(Array.Empty<string>(), Array.Empty<IndexFolderRow>(), Folder1);
        Assert.Equal(EntryOf(Id("24010000")).ItemUrl, address(Id("24010000")));
        Assert.Null(address(Id("24010000", flags: "EF000000")));
        Assert.Null(MissingMails.AddressesIn(Array.Empty<string>(), Array.Empty<IndexFolderRow>(), null)(Id("24010000")));
    }
}
