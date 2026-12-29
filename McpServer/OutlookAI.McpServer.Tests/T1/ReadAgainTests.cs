using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A mail that is not in the index although Windows Search is done was passed over, because the helper that read it crashed or hung
/// (measured 2026-12-28). It is read again before it is called one that cannot be read (question 260).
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

    /// <summary>Of an account on Exchange an id can be longer, and the index then files the mail at an address nobody can make from it.</summary>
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

        // The first one's time is over and the second is asked for now: neither is called unreadable before the second had its time.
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
            readAgain.Ask(mails, _ => Noon, 1, Noon, _ => throw new InvalidOperationException("Asked twice."));
            return urls.Select(u => u == "mapi16:/a").ToList();
        }

        readAgain.Ask(mails, _ => Noon, 1, Noon, Ask);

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
        Assert.Equal((missing, (byte)0xEF), (decoded!.EntryIdHex, decoded.RawFirstByte));
        Assert.Null(address(missing + "00"));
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
