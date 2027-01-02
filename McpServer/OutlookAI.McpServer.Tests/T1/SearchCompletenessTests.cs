// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The one function that decides whether a search can find every mail, and what leads up to it.</summary>
public sealed class SearchCompletenessTests
{
    private const string User = "mapi16://{S-1-5-21-1-2-3-1000}/";

    private static readonly StoreScopeInfo Alice = StoreScopeInfo.FromStorePrefix(User + "alice@example.com($1a)")!;
    private static readonly StoreScopeInfo Archive = StoreScopeInfo.FromStorePrefix(User + "Archive($2b)")!;

    private static IndexFolderCounts Index(params (string Path, long Items)[] folders) => IndexFolderCounts.Place(
        folders.Select(f => new IndexFolderCount(f.Path, f.Items)).ToList(), new[] { Alice, Archive },
        new Dictionary<string, IReadOnlyList<IndexFolderCount>>());

    private static OutlookFolderCount Folder(string path, long? items, long? foundWithNewMail = null)
        => new(path, path.Split('/')[^1], "id:" + path, items, foundWithNewMail);

    private static MailboxToJudge Mailbox(string name, StoreScopeInfo? store, params OutlookFolderCount[] folders)
        => new() { Name = name, IndexStore = store, Folders = folders };

    private static MailboxVerdict JudgeOne(MailboxToJudge mailbox, IndexFolderCounts index, WindowsSearchCondition windows)
        => Assert.Single(SearchCompleteness.Judge(new[] { mailbox }, index, windows, AtRest));

    /// <summary>Every difference has stood for as long as an announcement can take.</summary>
    private static TimeSpan AtRest(string folder, long inOutlook, long inIndex) => DifferenceWatch.AnnouncementTime;

    /// <summary>Both are asked of every folder and of every missing mail, and a mailbox can have thousands of each.</summary>
    [Fact]
    public void AFolderIsFoundByItsId_WithoutGoingThroughTheListForEach()
    {
        CountedList<OutlookFolderCount> folders = new(Folder("Inbox", 1), Folder("Inbox/Projects", 1));
        MailboxToJudge mailbox = new() { Name = "alice@example.com", IndexStore = Alice, Folders = folders };

        for (int i = 0; i < 9; i++)
        {
            Assert.Equal("Inbox/Projects", mailbox.PathOf("ID:Inbox/Projects", "elsewhere"));
            Assert.Equal("elsewhere", mailbox.PathOf("id:gone", "elsewhere"));
            Assert.False(mailbox.LeavesOutFolder("id:Inbox"));
        }

        Assert.Equal(1, folders.TimesRead);

        // Other folders are looked through anew.
        mailbox.Folders = new[] { Folder("Archive", 1) };
        Assert.Equal(("Archive", "elsewhere"), (mailbox.PathOf("id:Archive", "elsewhere"), mailbox.PathOf("id:Inbox", "elsewhere")));
    }

    // ================================================================ the verdict on two numbers

    [Theory]
    [InlineData(5L, 5L, WindowsSearchCondition.Done, SearchVerdict.Complete)]
    [InlineData(5L, 5L, WindowsSearchCondition.Working, SearchVerdict.Complete)]
    [InlineData(5L, 5L, WindowsSearchCondition.Stuck, SearchVerdict.Stopped)]
    [InlineData(5L, 5L, WindowsSearchCondition.Stopped, SearchVerdict.Stopped)]
    [InlineData(5L, 5L, WindowsSearchCondition.NoAnswer, SearchVerdict.NoAnswer)]
    [InlineData(0L, 0L, WindowsSearchCondition.Done, SearchVerdict.Complete)]
    [InlineData(0L, 0L, WindowsSearchCondition.Stopped, SearchVerdict.Complete)]
    [InlineData(0L, 5L, WindowsSearchCondition.Stuck, SearchVerdict.Complete)]
    [InlineData(0L, 0L, WindowsSearchCondition.NoAnswer, SearchVerdict.Complete)]
    [InlineData(5L, 3L, WindowsSearchCondition.Working, SearchVerdict.Behind)]
    [InlineData(3L, 5L, WindowsSearchCondition.Working, SearchVerdict.MoreInIndex)]
    [InlineData(0L, 5L, WindowsSearchCondition.Working, SearchVerdict.Complete)]
    [InlineData(0L, 5L, WindowsSearchCondition.Done, SearchVerdict.Complete)]
    [InlineData(5L, 3L, WindowsSearchCondition.Stopped, SearchVerdict.Stopped)]
    [InlineData(5L, 3L, WindowsSearchCondition.Stuck, SearchVerdict.Stopped)]
    [InlineData(5L, 3L, WindowsSearchCondition.NoAnswer, SearchVerdict.NoAnswer)]
    [InlineData(3L, 5L, WindowsSearchCondition.Stopped, SearchVerdict.Stopped)]
    [InlineData(3L, 5L, WindowsSearchCondition.NoAnswer, SearchVerdict.NoAnswer)]
    [InlineData(5L, 3L, WindowsSearchCondition.Done, SearchVerdict.UnreadableMails)]
    [InlineData(3L, 5L, WindowsSearchCondition.Done, SearchVerdict.MoreInIndex)]
    [InlineData(null, 5L, WindowsSearchCondition.Done, SearchVerdict.CannotJudge)]
    [InlineData(null, 0L, WindowsSearchCondition.Working, SearchVerdict.CannotJudge)]
    [InlineData(null, 0L, WindowsSearchCondition.Stopped, SearchVerdict.CannotJudge)]
    public void TwoNumbersAndWindowsState_GiveOneVerdict(long? outlook, long index, WindowsSearchCondition windows, SearchVerdict expected)
    {
        Assert.Equal(expected, SearchCompleteness.Judge(outlook, index, windows, DifferenceWatch.AnnouncementTime));
    }

    [Theory]
    [InlineData(5L, 3L, WindowsSearchCondition.Done, SearchVerdict.Behind)]
    [InlineData(3L, 5L, WindowsSearchCondition.Done, SearchVerdict.MoreInIndex)]
    [InlineData(5L, 5L, WindowsSearchCondition.Done, SearchVerdict.Complete)]
    [InlineData(5L, 3L, WindowsSearchCondition.NoAnswer, SearchVerdict.NoAnswer)]
    public void AnIdleWindowsSearch_IsNotDone_UntilItCanHaveHeardOfTheChange(
        long outlook, long index, WindowsSearchCondition windows, SearchVerdict expected)
    {
        Assert.Equal(expected, SearchCompleteness.Judge(outlook, index, windows, DifferenceWatch.AnnouncementTime - TimeSpan.FromTicks(1)));
    }

    [Fact]
    public void ADifference_StandsFromTheFirstLookAtTheseTwoNumbers_WhileWindowsIsIdle()
    {
        DifferenceWatch watch = new();
        TimeSpan Look(long outlook, long index, bool idle, int second) => watch.StoodFor("Inbox", outlook, index, idle, Start.AddSeconds(second));

        Assert.Equal(TimeSpan.Zero, Look(5, 3, true, 0));
        Assert.Equal(TimeSpan.FromSeconds(30), Look(5, 3, true, 30));
        Assert.Equal(TimeSpan.FromSeconds(30), watch.StoodFor("INBOX", 5, 3, true, Start.AddSeconds(30)));

        // Either number moving and equal numbers each start it again.
        Assert.Equal(TimeSpan.Zero, Look(6, 3, true, 40));
        Assert.Equal(TimeSpan.Zero, Look(6, 4, true, 50));
        Assert.Equal(TimeSpan.Zero, Look(6, 6, true, 60));
        Assert.Equal(TimeSpan.Zero, Look(6, 4, true, 70));

        // So does work for Windows Search, and the time then counts from the first look that finds it idle.
        Assert.Equal(TimeSpan.Zero, Look(6, 4, false, 80));
        Assert.Equal(TimeSpan.Zero, Look(6, 4, true, 90));
        Assert.Equal(TimeSpan.FromSeconds(10), Look(6, 4, true, 100));

        // Nobody looked for longer than anybody is told to wait: the numbers can be another mail's by now.
        Assert.Equal(TimeSpan.FromSeconds(300), Look(6, 4, true, 390));
        Assert.Equal(TimeSpan.Zero, Look(6, 4, true, 691));
        Assert.Equal(TimeSpan.FromSeconds(300), Look(6, 4, true, 991));

        // Another folder is another clock.
        Assert.Equal(TimeSpan.Zero, watch.StoodFor("Sent Items", 6, 4, true, Start.AddSeconds(992)));
    }

    /// <summary>A server runs for weeks, and every new process of the indexer and every new mail has keys of its own.</summary>
    [Fact]
    public void ADifferenceNobodyFollowsUp_IsForgotten()
    {
        DifferenceWatch watch = new();
        for (int i = 0; i < 100; i++)
        {
            watch.StoodFor("folder " + i, 5, 3, true, Start.AddMinutes(i));
        }

        // Cleared once in five minutes, of what nobody looked at for as long.
        Assert.InRange(watch.Remembered, 1, 11);
        Assert.Equal(TimeSpan.FromMinutes(1), watch.StoodFor("folder 99", 5, 3, true, Start.AddMinutes(100)));
    }

    [Fact]
    public void AFolderLookedAtByItself_AndTogetherWithItsNamesake_HaveAClockEach()
    {
        // The index files a shared mailbox's folders by name: "Inbox/Offers" and "Old/Offers" are one place there.
        List<string> clocks = new();
        void Look(params string[] paths)
        {
            MailboxToJudge sales = Mailbox("Sales", Alice, paths.Select(p => Folder(p, 4)).ToArray());
            sales.FiledAs = "Sales";
            SearchCompleteness.Judge(new[] { sales }, Index(("/alice@example.com/Sales/Offers", 6)), WindowsSearchCondition.Done, (clock, _, _) =>
            {
                clocks.Add(clock);
                return TimeSpan.Zero;
            });
        }

        Look("Inbox/Offers", "Old/Offers");
        Look("Old/Offers", "Inbox/Offers");
        Look("Old/Offers");
        Assert.Equal(3, clocks.Count);
        Assert.Equal(clocks[0], clocks[1]);
        Assert.NotEqual(clocks[0], clocks[2]);
    }

    [Fact]
    public void AMailbox_TakesItsWorstFolder_AndCountsMissingAndLeftoverApart()
    {
        MailboxVerdict verdict = JudgeOne(
            Mailbox("alice@example.com", Alice, Folder("Inbox", 10), Folder("Sent Items", 4), Folder("Inbox/Sub", 1)),
            Index(("/alice@example.com/Inbox", 8), ("/alice@example.com/Sent Items", 6), ("/alice@example.com/Inbox/Sub", 1)),
            WindowsSearchCondition.Done);

        // 15 in each: two missing in one folder and two left over in another add up to the same total, and are not equal.
        Assert.Equal((15L, 15L), (verdict.InOutlook, verdict.InIndex));
        Assert.Equal((2L, 2L), (verdict.Missing, verdict.Leftover));
        Assert.Equal(SearchVerdict.UnreadableMails, verdict.Verdict);
        Assert.Equal(new[] { SearchVerdict.UnreadableMails, SearchVerdict.MoreInIndex, SearchVerdict.Complete }, verdict.Folders.Select(f => f.Verdict));
    }

    [Fact]
    public void WhatASweepReadFromOutlook_CountsAsFound()
    {
        IndexFolderCounts index = Index(("/alice@example.com/Inbox", 8));
        Assert.Equal(SearchVerdict.Complete, JudgeOne(Mailbox("alice@example.com", Alice, Folder("Inbox", 10, 10)), index, WindowsSearchCondition.Done).Verdict);

        // A sweep that stopped at its own cap read one of the two: the numbers differ, and that is what says so.
        Assert.Equal(SearchVerdict.UnreadableMails, JudgeOne(Mailbox("alice@example.com", Alice, Folder("Inbox", 10, 9)), index, WindowsSearchCondition.Done).Verdict);
    }

    [Fact]
    public void AnObstacle_OutranksEqualNumbers()
    {
        MailboxToJudge mailbox = Mailbox("alice@example.com", Alice, Folder("Inbox", 8));
        mailbox.Obstacles = new[] { MailboxObstacle.KeptOnlyPartly };
        Assert.Equal(SearchVerdict.CannotJudge, JudgeOne(mailbox, Index(("/alice@example.com/Inbox", 8)), WindowsSearchCondition.Done).Verdict);
    }

    [Fact]
    public void AnIndexReadOnlyInPart_CannotJudgeAnyFolder()
    {
        IndexFolderCounts cut = IndexFolderCounts.Place(
            new[] { new IndexFolderCount("/Archive/Inbox", 1) }, new[] { Archive }, new Dictionary<string, IReadOnlyList<IndexFolderCount>>(), cut: new[] { Archive.StorePrefix });
        Assert.Equal(SearchVerdict.CannotJudge, JudgeOne(Mailbox("Archive", Archive, Folder("Inbox", 1)), cut, WindowsSearchCondition.Done).Verdict);
    }

    [Fact]
    public void AMailboxWithoutFolders_HasNothingToMiss()
    {
        Assert.Equal(SearchVerdict.Complete, JudgeOne(Mailbox("Archive", null), Index(), WindowsSearchCondition.Done).Verdict);
    }

    // ================================================================ which folder is which

    [Fact]
    public void FoldersOfOneNameInTwoMailboxes_AreComparedApart()
    {
        IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
            new[] { Mailbox("alice@example.com", Alice, Folder("Inbox", 3)), Mailbox("Archive", Archive, Folder("Inbox", 5)) },
            Index(("/alice@example.com/Inbox", 5), ("/Archive/Inbox", 3)), WindowsSearchCondition.Done, AtRest);
        Assert.Equal(new[] { SearchVerdict.MoreInIndex, SearchVerdict.UnreadableMails }, verdicts.Select(v => v.Verdict));
    }

    [Fact]
    public void ASharedMailboxsFolders_AreComparedByTheirFlatPath_AndNamesakesTogether()
    {
        // In Outlook: Inbox, Projects/2026 and Archive/2026. The index files both 2026 folders as Sales/2026.
        MailboxToJudge shared = Mailbox("Sales", Alice, Folder("Inbox", 4), Folder("Projects", 0), Folder("Projects/2026", 2), Folder("Archive/2026", 3));
        shared.FiledAs = "Sales";
        MailboxToJudge account = Mailbox("alice@example.com", Alice, Folder("Inbox", 1));
        account.SharedMailboxes = new[] { "Sales" };
        IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
            new[] { account, shared },
            Index(("/alice@example.com/Inbox", 1), ("/alice@example.com/Sales/Inbox", 4), ("/alice@example.com/Sales/2026", 5)),
            WindowsSearchCondition.Done, AtRest);

        Assert.All(verdicts, v => Assert.Equal(SearchVerdict.Complete, v.Verdict));

        // The shared mailbox's folders are not the account's leftovers, and the two namesakes are one comparison.
        Assert.Single(verdicts[0].Folders);
        FolderVerdict together = Assert.Single(verdicts[1].Folders, f => f.FolderEntryIds.Count == 2);
        Assert.Equal((5L, 5L), (together.InOutlook!.Value, together.InIndex));
    }

    [Fact]
    public void WhatTheIndexHoldsOfAMailboxItself_IsNoFolderThatIsGone()
    {
        // A shared mailbox has a blank entry there for about each of its folders.
        MailboxToJudge shared = Mailbox("Sales", Alice, Folder("Inbox", 4));
        shared.FiledAs = "Sales";
        MailboxToJudge account = Mailbox("alice@example.com", Alice, Folder("Inbox", 1));
        account.SharedMailboxes = new[] { "Sales" };
        IReadOnlyList<MailboxVerdict> verdicts = SearchCompleteness.Judge(
            new[] { account, shared },
            Index(("/alice@example.com", 2), ("/alice@example.com/Inbox", 1), ("/alice@example.com/Sales", 58), ("/alice@example.com/Sales/Inbox", 4), ("/alice@example.com/Sales/Old", 3)),
            WindowsSearchCondition.Done, AtRest);

        Assert.Equal(new[] { SearchVerdict.Complete, SearchVerdict.Complete }, verdicts.Select(v => v.Verdict));
        Assert.Equal(new[] { 0L, 3L }, verdicts.Select(v => v.Leftover));
        Assert.Equal(new[] { 1L, 7L }, verdicts.Select(v => v.InIndex));
    }

    [Fact]
    public void AFolderTheIndexStillHolds_AndOutlookDoesNot_IsALeftoverThatHidesNoMail_UnlessItIsOutOfScope()
    {
        IndexFolderCounts index = Index(("/Archive/Inbox", 2), ("/Archive/Old", 9));
        MailboxToJudge whole = Mailbox("Archive", Archive, Folder("Inbox", 2));
        MailboxVerdict verdict = JudgeOne(whole, index, WindowsSearchCondition.Done);
        Assert.Equal((SearchVerdict.Complete, 9L, 0L), (verdict.Verdict, verdict.Leftover, verdict.Missing));
        Assert.Empty(Assert.Single(verdict.Folders, f => f.Path == "Old").FolderEntryIds);

        // Asked about one folder only, the others are nobody's concern.
        whole.WholeMailbox = false;
        Assert.Equal(0, JudgeOne(whole, index, WindowsSearchCondition.Done).Leftover);
    }

    [Fact]
    public void WhatIsMissingFromNotSearchable_IsComparedByItself_UnlessTheIndexFilesTheFolderWithAnother()
    {
        MailboxVerdict verdict = JudgeOne(
            Mailbox("Archive", Archive, Folder("Inbox", 2), Folder("Not searchable", 3), Folder("Not searchable/2026", 1)),
            Index(("/Archive/Inbox", 2), ("/Archive/Not searchable", 1)), WindowsSearchCondition.Done);
        Assert.Equal((SearchVerdict.Complete, 0L, 2L), (verdict.Verdict, verdict.Missing, verdict.InOutlook));
        Assert.Equal(new[] { ("Not searchable", 3L, 1L), ("Not searchable/2026", 1L, 0L) }, verdict.SetAside.Select(f => (f.Path, f.InOutlook!.Value, f.InIndex)));
        Assert.Equal(new[] { "Inbox", "Not searchable", "Not searchable/2026" }, verdict.Searched.Select(f => f.Path));

        // In a shared mailbox the index files folders of one name as one, so what is missing there can be missing from the other.
        MailboxToJudge shared = Mailbox("Sales", Alice, Folder("Not searchable", 1), Folder("Inbox/Not searchable", 1));
        shared.FiledAs = "Sales";
        MailboxVerdict together = JudgeOne(shared, Index(("/alice@example.com/Sales/Not searchable", 1)), WindowsSearchCondition.Done);
        Assert.Equal((1L, 0), (together.Missing, together.SetAside.Count));
    }

    [Fact]
    public void AFolderWithoutACount_MakesItsWholeComparisonUnknown()
    {
        MailboxVerdict verdict = JudgeOne(
            Mailbox("Archive", Archive, Folder("Inbox", 2), Folder("Broken", null)), Index(("/Archive/Inbox", 2)), WindowsSearchCondition.Done);
        Assert.Equal(SearchVerdict.CannotJudge, verdict.Verdict);
        Assert.Null(Assert.Single(verdict.Folders, f => f.Path == "Broken").InOutlook);
    }

    // ================================================================ whether a mailbox can be judged

    private static MailboxFacts DataFile() => new() { IsExchange = false, InWindowsSearchScope = true, InTheIndex = true, HoldsMail = true };

    private static MailboxFacts Exchange() => new()
    {
        IsExchange = true, IsCached = true, KeepsAllMail = true, ConnectionMode = 700, InWindowsSearchScope = true, InTheIndex = true, HoldsMail = true,
    };

    [Fact]
    public void AnIndexedDataFile_AndAWholeConnectedExchangeMailbox_CanBeJudged()
    {
        Assert.Empty(MailboxReadiness.ObstaclesOf(DataFile()));
        Assert.Empty(MailboxReadiness.ObstaclesOf(Exchange()));
    }

    public static TheoryData<string, MailboxObstacle> ExchangeObstacles() => new()
    {
        { "notCached", MailboxObstacle.NotKeptOnThisPc },
        { "sharedNotIndexed", MailboxObstacle.SharedNotInTheIndex },
        { "cachedUnknown", MailboxObstacle.NotKeptOnThisPc },
        { "partly", MailboxObstacle.KeptOnlyPartly },
        { "notRestarted", MailboxObstacle.OutlookNotRestarted },
        { "periodUnknown", MailboxObstacle.OfflinePeriodUnknown },
        { "offline", MailboxObstacle.NotConnected },
        { "disconnected", MailboxObstacle.NotConnected },
        { "headers", MailboxObstacle.HeadersOnly },
        { "connectionUnknown", MailboxObstacle.ConnectionUnknown },
        { "noExchange", MailboxObstacle.ConnectionUnknown },
        { "kindUnknown", MailboxObstacle.NotKeptOnThisPc },
        { "outOfScope", MailboxObstacle.LeftOutOfWindowsSearch },
        { "scopeUnknown", MailboxObstacle.WindowsSearchScopeUnknown },
        { "notIndexed", MailboxObstacle.NotInTheIndex },
        { "moved", MailboxObstacle.IndexedAtAnotherPlace },
        { "ambiguous", MailboxObstacle.SharesItsIndexStore },
        { "walkCut", MailboxObstacle.FoldersNotAllRead },
        { "folderDoesNotOpen", MailboxObstacle.FoldersStayUnread },
        { "notOpened", MailboxObstacle.NotOpened },
        { "imap", MailboxObstacle.SyncedWithItsServer },
        { "accountsUnread", MailboxObstacle.OfflinePeriodUnknown },
        { "nothingHereYet", MailboxObstacle.NoMailHereYet },
        { "moreOnTheServer", MailboxObstacle.NotAllHereYet },
        { "allOnTheServer", MailboxObstacle.NotAllHereYet },
        { "sharedAndEmpty", MailboxObstacle.NoMailHereYet },
    };

    [Theory]
    [MemberData(nameof(ExchangeObstacles))]
    public void EachThingThatWouldMakeTheNumbersMeanNothing_IsAnObstacle_AndHasWords(string change, MailboxObstacle expected)
    {
        MailboxFacts facts = Exchange();
        switch (change)
        {
            case "notCached": facts.IsCached = false; break;
            case "sharedNotIndexed": facts.IsShared = true; facts.IsCached = false; facts.InTheIndex = false; break;
            case "cachedUnknown": facts.IsCached = null; break;
            case "partly": facts.KeepsAllMail = false; break;
            case "notRestarted": facts.KeepsAllMail = false; facts.WaitsForRestart = true; break;
            case "periodUnknown": facts.KeepsAllMail = null; break;
            case "offline": facts.ConnectionMode = 200; break;
            case "disconnected": facts.ConnectionMode = 400; break;
            case "headers": facts.ConnectionMode = 500; break;
            case "connectionUnknown": facts.ConnectionMode = null; break;
            case "noExchange": facts.ConnectionMode = 0; break;
            case "kindUnknown": facts.IsExchange = null; facts.IsCached = null; break;
            case "outOfScope": facts.InWindowsSearchScope = false; break;
            case "scopeUnknown": facts.InWindowsSearchScope = null; break;
            case "notIndexed": facts.InTheIndex = false; break;
            case "moved": facts.InTheIndex = false; facts.IndexedAtAnotherPlace = true; break;
            case "ambiguous": facts.SharesItsIndexStore = true; facts.InTheIndex = false; break;
            case "walkCut": facts.FoldersAllRead = false; break;
            case "folderDoesNotOpen": (facts.FoldersAllRead, facts.FoldersStayUnread) = (false, true); break;
            case "notOpened": facts.Opened = false; break;
            case "imap": (facts.IsExchange, facts.IsServerCopy) = (false, true); break;
            case "moreOnTheServer": (facts.OnServerOnly, facts.KeepsAllMail) = (3, null); break;
            case "allOnTheServer": (facts.OnServerOnly, facts.IsEmpty, facts.HoldsMail) = (3, true, false); break;
            case "accountsUnread": (facts.IsExchange, facts.IsServerCopy) = (false, null); break;
            case "nothingHereYet": (facts.HoldsMail, facts.IsEmpty) = (false, true); break;
            case "sharedAndEmpty": (facts.IsShared, facts.IsCached, facts.InTheIndex, facts.HoldsMail, facts.IsEmpty) = (true, false, false, false, true); break;
        }

        Assert.Equal(expected, Assert.Single(MailboxReadiness.ObstaclesOf(facts)));
        Assert.Contains("'Sales'", MailboxReadiness.Describe(expected, "Sales"), StringComparison.Ordinal);
    }

    /// <summary>With a longer period the older mail comes without its text too, so that is what a refusal names first.</summary>
    [Fact]
    public void WhereOnlyHeadersComeAndOnlyOfTheLastMonths_TheHeadersAreFirst()
    {
        MailboxFacts facts = Exchange();
        (facts.ConnectionMode, facts.KeepsAllMail) = (500, false);
        Assert.Equal(new[] { MailboxObstacle.HeadersOnly, MailboxObstacle.KeptOnlyPartly }, MailboxReadiness.ObstaclesOf(facts));

        // An Outlook that is not connected is over sooner than a period that is too short.
        (facts.ConnectionMode, facts.KeepsAllMail) = (400, false);
        Assert.Equal(new[] { MailboxObstacle.KeptOnlyPartly, MailboxObstacle.NotConnected }, MailboxReadiness.ObstaclesOf(facts));
    }

    [Fact]
    public void ADataFile_IsNotAskedTheExchangeQuestions_AndAnEmptyOneNeedsNoIndex()
    {
        MailboxFacts facts = DataFile();
        facts.IsCached = null;
        facts.ConnectionMode = 100;
        Assert.Empty(MailboxReadiness.ObstaclesOf(facts));

        facts.InTheIndex = false;
        Assert.Equal(MailboxObstacle.NotInTheIndex, Assert.Single(MailboxReadiness.ObstaclesOf(facts)));
        facts.HoldsMail = false;
        Assert.Empty(MailboxReadiness.ObstaclesOf(facts));
    }

    [Fact]
    public void AMailboxWithoutMail_NeedsNoIndexAndNoCache_UnlessItsFoldersWereNotAllRead()
    {
        MailboxFacts leftOut = DataFile();
        (leftOut.HoldsMail, leftOut.InTheIndex, leftOut.InWindowsSearchScope) = (false, false, false);
        MailboxFacts online = Exchange();
        (online.HoldsMail, online.IsEmpty, online.InTheIndex, online.IsCached) = (false, true, false, false);
        Assert.Empty(MailboxReadiness.ObstaclesOf(leftOut));
        Assert.Empty(MailboxReadiness.ObstaclesOf(online));

        leftOut.FoldersAllRead = online.FoldersAllRead = false;
        Assert.Equal(new[] { MailboxObstacle.LeftOutOfWindowsSearch, MailboxObstacle.FoldersNotAllRead }, MailboxReadiness.ObstaclesOf(leftOut));
        Assert.Equal(MailboxObstacle.NotKeptOnThisPc, Assert.Single(MailboxReadiness.ObstaclesOf(online)));

        // One folder without mail, in a mailbox that has some.
        MailboxFacts folder = Exchange();
        folder.HoldsMail = false;
        Assert.Empty(MailboxReadiness.ObstaclesOf(folder));

        // Without mail in this folder and kept only in part: its older mail is on the server.
        MailboxFacts partly = Exchange();
        (partly.HoldsMail, partly.KeepsAllMail) = (false, false);
        Assert.Equal(MailboxObstacle.KeptOnlyPartly, Assert.Single(MailboxReadiness.ObstaclesOf(partly)));
    }

    /// <summary>
    /// Outlook says of an IMAP mailbox's store what it says of a data file; only its account's type tells them apart:
    /// 0 Exchange, 1 IMAP, 2 POP3, 3 HTTP, 4 Exchange ActiveSync (Outlook.com), 5 another.
    /// </summary>
    [Theory]
    [InlineData(0, false)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    [InlineData(3, null)]
    [InlineData(4, true)]
    [InlineData(5, null)]
    [InlineData(null, null)]
    public void AStoreThatIsNotExchange_IsACopyOfItsServer_WhenAnImapOrOutlookComAccountDeliversToIt(int? accountType, bool? expected)
    {
        ComAccountConnection other = new("alice@example.com", "AA10", 700, 0);
        ComConnectionModes modes = new(700, new[] { other, new ComAccountConnection("bob@example.com", "AA20", 0, accountType) });
        Assert.Equal(expected, modes.IsServerCopy("aa20"));

        // A file no account delivers to is a file of this PC, unless an account did not read or does not say where it delivers.
        Assert.False(modes.IsServerCopy("AA30"));
        Assert.Null(new ComConnectionModes(700, new[] { other }, allRead: false).IsServerCopy("AA30"));
        Assert.Equal(expected == false ? false : null, new ComConnectionModes(700, new[] { new ComAccountConnection("bob@example.com", null, 0, accountType) }).IsServerCopy("AA30"));
    }

    [Theory]
    [InlineData(null, true)]
    [InlineData("", true)]
    [InlineData("IPF.Note", true)]
    [InlineData("IPF.Note.OutlookHomepage", true)]
    [InlineData("IPF.Contact", false)]
    [InlineData("ipf.contact.moc.quickcontacts", false)]
    [InlineData("IPF.Contacts", true)]
    [InlineData("IPF.Appointment", false)]
    [InlineData("IPF.Task", false)]
    [InlineData("IPF.StickyNote", false)]
    [InlineData("IPF.Journal", false)]
    public void AFolderIsForMail_UnlessItsClassSaysOtherwise(string? containerClass, bool expected)
        => Assert.Equal(expected, OutlookComSession.IsMailFolderClass(containerClass));

    [Theory]
    [InlineData(null, true)]
    [InlineData("IPM.Note.SMIME", true)]
    [InlineData("REPORT.IPM.Note.NDR", true)]
    [InlineData("IPM.Schedule.Meeting.Request", true)]
    [InlineData("IPM.TaskRequest", true)]
    [InlineData("IPM.Task", false)]
    [InlineData("IPM.Contact.Custom", false)]
    [InlineData("IPM.DistList", false)]
    [InlineData("IPM.Appointment", false)]
    [InlineData("IPM.StickyNote", false)]
    [InlineData("IPM.Activity", false)]
    public void AnItemIsMail_UnlessItsClassSaysOtherwise(string? messageClass, bool expected)
        => Assert.Equal(expected, OutlookComSession.IsMailItemClass(messageClass));

    // ================================================================ what Windows Search is doing

    private static WindowsSearchReading Reading(int? status, long waiting = 0, int pausedReason = 0, long items = 100) => new()
    {
        Status = status, Waiting = waiting, PausedReason = pausedReason, ItemsInIndex = items,
    };

    [Theory]
    [InlineData(null, 0L, 0, WindowsSearchCondition.NoAnswer)]
    [InlineData(0, 0L, 0, WindowsSearchCondition.Done)]
    [InlineData(0, 3L, 0, WindowsSearchCondition.Working)]
    [InlineData(2, 0L, 0, WindowsSearchCondition.Working)]
    [InlineData(5, 0L, 0, WindowsSearchCondition.Working)]
    [InlineData(6, 0L, 0, WindowsSearchCondition.Stopped)]
    [InlineData(1, 9L, 0, WindowsSearchCondition.Stopped)]
    [InlineData(1, 9L, 6, WindowsSearchCondition.Stopped)]
    [InlineData(1, 9L, 9, WindowsSearchCondition.Stopped)]
    [InlineData(1, 9L, 8, WindowsSearchCondition.Working)]
    [InlineData(1, 9L, 2, WindowsSearchCondition.Working)]
    public void OneReading_SaysWhatWindowsIsDoing(int? status, long waiting, int pausedReason, WindowsSearchCondition expected)
    {
        Assert.Equal(expected, WindowsSearchWatch.ConditionOf(Reading(status, waiting, pausedReason), TimeSpan.Zero));
    }

    [Fact]
    public void AServiceThatDoesNotRun_IsStopped_AndIsNoLateAnswer()
    {
        WindowsSearchReading off = new() { Running = false };
        Assert.Equal((WindowsSearchCondition.Stopped, "notRunning"), (WindowsSearchWatch.ConditionOf(off, TimeSpan.Zero), off.StatusName));
        Assert.Equal((WindowsSearchCondition.NoAnswer, "noAnswer"), (WindowsSearchWatch.ConditionOf(Reading(null), TimeSpan.Zero), Reading(null).StatusName));
    }

    private static readonly DateTime Start = new(2026, 12, 23, 9, 0, 0, DateTimeKind.Utc);

    [Fact]
    public void AnIndexWhoseQueueOnlyGrows_IsStuck_AfterEightMinutesWithoutAnyMovement()
    {
        // A stuck index as seen on a real PC: it is processing notifications and is not paused, and its queue only grows.
        WindowsSearchWatch watch = new();
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 100), 50, Start, out _));
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 200), 50, Start.AddMinutes(4), out _));
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 400), 50, Start.AddMinutes(8), out _));
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Reading(5, 1069), 50, Start.AddSeconds(481), out TimeSpan standstill));
        Assert.Equal(TimeSpan.FromSeconds(481), standstill);
    }

    [Theory]
    [InlineData(99L, 100L, 50L)]
    [InlineData(100L, 101L, 50L)]
    [InlineData(100L, 100L, 51L)]
    public void AnythingThatMoves_StartsTheClockAgain(long waiting, long items, long mails)
    {
        WindowsSearchWatch watch = new();
        watch.Observe(Reading(5, 100, items: 100), 50, Start, out _);
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, waiting, items: items), mails, Start.AddHours(1), out TimeSpan standstill));
        Assert.Equal(TimeSpan.Zero, standstill);
    }

    /// <summary>Another process is a service that was started anew, by whomever, whatever its numbers say.</summary>
    [Fact]
    public void AServiceThatWasRestarted_HasNotBeenStandingStill()
    {
        WindowsSearchWatch watch = new();
        WindowsSearchReading Of(int? process)
        {
            WindowsSearchReading reading = Reading(5, 100);
            reading.ProcessId = process;
            return reading;
        }

        watch.Observe(Of(4711), 50, Start, out _);
        watch.Observe(Of(4711), 50, Start.AddMinutes(5), out _);
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Of(4712), 50, Start.AddMinutes(10), out TimeSpan standstill));
        Assert.Equal(TimeSpan.Zero, standstill);
        watch.Observe(Of(4712), 50, Start.AddMinutes(15), out _);
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Of(4712), 50, Start.AddMinutes(20), out _));

        // A process that does not read is no other process, and the one read before it is still remembered.
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Of(null), 50, Start.AddMinutes(25), out _));
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Of(4713), 50, Start.AddMinutes(30), out _));
    }

    /// <summary>
    /// What happened while nobody looked is not known: it can have been done and be at work again, with the same numbers. So the time
    /// from before counts only once looks that follow each other saw it stand for longer than a working index ever does.
    /// </summary>
    [Fact]
    public void TheSameNumbersAfterAnHourInWhichNobodyLooked_AreNoStandstillYet()
    {
        WindowsSearchWatch watch = new();
        watch.Observe(Reading(5, 100), 50, Start, out _);
        DateTime later = Start.AddHours(1);
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 100), 50, later, out TimeSpan standstill));
        Assert.Equal(TimeSpan.Zero, standstill);
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 100), 50, later.AddSeconds(29), out standstill));
        Assert.Equal(TimeSpan.FromSeconds(29), standstill);
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Reading(5, 100), 50, later.AddSeconds(30), out standstill));
        Assert.Equal(TimeSpan.FromHours(1) + TimeSpan.FromSeconds(30), standstill);

        // One that was stuck stays so until something moves, however long nobody looked.
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Reading(5, 100), 50, later.AddHours(1), out _));
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 99), 50, later.AddHours(1).AddSeconds(5), out _));
    }

    [Fact]
    public void APauseThatEnded_WasNoStandstill()
    {
        WindowsSearchWatch watch = new();
        watch.Observe(Reading(5, 7), 50, Start, out _);
        foreach (int minute in new[] { 3, 6, 9 })
        {
            Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(1, 7, pausedReason: 8), 50, Start.AddMinutes(minute), out _));
        }

        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 7), 50, Start.AddMinutes(10), out TimeSpan standstill));
        Assert.Equal(TimeSpan.FromMinutes(1), standstill);
    }

    /// <summary>A look that counted no mails says nothing of their number, and starts no clock.</summary>
    [Fact]
    public void ALookWithoutACount_NeitherMovesAnythingNorHidesWhatMoved()
    {
        WindowsSearchWatch watch = new();
        watch.Observe(Reading(5, 100), null, Start, out _);
        watch.Observe(Reading(5, 100), 50, Start.AddMinutes(4), out _);
        Assert.Equal(WindowsSearchCondition.Stuck, watch.Observe(Reading(5, 100), null, Start.AddMinutes(9), out TimeSpan standstill));
        Assert.Equal(TimeSpan.FromMinutes(9), standstill);
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 100), 51, Start.AddMinutes(10), out _));
    }

    [Fact]
    public void AnIdleHour_IsNoStandstill_AndNeitherIsAPauseThatEndsByItself()
    {
        WindowsSearchWatch watch = new();
        Assert.Equal(WindowsSearchCondition.Done, watch.Observe(Reading(0), 50, Start, out _));
        Assert.Equal(WindowsSearchCondition.Done, watch.Observe(Reading(0), 50, Start.AddHours(1), out _));
        Assert.Equal(WindowsSearchCondition.Working, watch.Observe(Reading(5, 7), 50, Start.AddHours(1).AddSeconds(1), out _));

        Assert.Equal(WindowsSearchCondition.Working, WindowsSearchWatch.ConditionOf(Reading(1, 7, pausedReason: 8), TimeSpan.FromDays(1)));
    }
}
