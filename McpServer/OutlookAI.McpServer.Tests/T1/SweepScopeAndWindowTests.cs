using System;
using System.Collections.Generic;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The new-mail check of a search: what its <c>sweep</c> block says is about the mailbox searched, and how far back the check
/// reads is decided per mailbox. Whether the search may answer is not decided by it but by the numbers of mails
/// (<see cref="SearchAnswerOrRefusalTests"/>), so a folder that failed in another mailbox cannot refuse a search, and one
/// that failed in this mailbox can only when mail is missing.
/// </summary>
public sealed class SweepScopeAndWindowTests
{
    private const string StoreA = "alice@example.com";
    private const string StoreB = "bob@example.com";

    /// <summary>An archive-only data file: a store with none of the four arrival-path folders.</summary>
    private const string StoreC = "Archive Old.pst";

    // ============================================ (1) counters belong to ONE store

    /// <summary>
    /// A has its four folders read. B lacks one, has one that did not open and one whose mails did not list, and six mails that
    /// did not open. C is a data file without any default folder.
    /// </summary>
    private static ComSweepResult ThreeStores()
    {
        return new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 6,
            foldersSkipped: 1,
            sweptFolders: new[]
            {
                StoreA + "/Inbox", StoreA + "/Sent Items", StoreA + "/Deleted Items", StoreA + "/Junk Email", StoreB + "/Inbox", StoreB + "/Sent Items",
            },
            foldersFailed: 1,
            foldersAbsent: 5,
            itemCappedFolders: new[] { StoreB + "/Inbox" },
            perStore: new[]
            {
                new ComStoreSweepCounters(StoreA, foldersSwept: 4, foldersSkipped: 0, foldersFailed: 0, foldersAbsent: 0),
                new ComStoreSweepCounters(StoreB, foldersSwept: 2, foldersSkipped: 1, foldersFailed: 1, foldersAbsent: 1, rowsUnreadable: 6),
                new ComStoreSweepCounters(StoreC, foldersSwept: 0, foldersSkipped: 0, foldersFailed: 0, foldersAbsent: 4),
            },
            rowsUnreadable: 6);
    }

    private static SweepInfo Applied(ComSweepResult result, string? store)
    {
        SweepInfo info = new SweepInfo { Performed = true };
        MailService.ApplySweepCounters(info, result.ById(), store == null ? null : new SweptStore(SweepResults.IdOf(store)));
        return info;
    }

    private static (int Swept, int Skipped, int Failed, int? Absent, int Unreadable, int? Listed, int? Capped) Tally(ComSweepResult result, string? store)
    {
        SweepInfo info = Applied(result, store);
        return (info.FoldersSwept, info.FoldersSkipped, info.FoldersFailed, info.FoldersAbsent, info.RowsUnreadable, info.Folders?.Count, info.ItemCappedFolders?.Count);
    }

    [Fact]
    public void TheTally_IsThatOfTheMailboxSearched_AndNeverAnotherOnes()
    {
        ComSweepResult result = ThreeStores();

        Assert.Equal((4, 0, 0, null, 0, 4, null), Tally(result, StoreA));
        Assert.Equal((2, 1, 1, 1, 6, 2, 1), Tally(result, StoreB));
        Assert.Equal((0, 0, 0, 4, 0, null, null), Tally(result, StoreC));
        Assert.Equal((6, 1, 1, 5, 6, 6, 1), Tally(result, store: null));

        // A mailbox the check never reached has nothing, and does not borrow the totals.
        Assert.Equal((0, 0, 0, null, 0, null, null), Tally(result, "carol@example.com"));
    }

    [Fact]
    public void AResultWithoutATallyPerMailbox_GivesNoMailboxTheTotals()
    {
        ComSweepResult result = new ComSweepResult(
            Array.Empty<ComMailBrief>(), foldersSwept: 8, foldersSkipped: 3, sweptFolders: new[] { StoreB + "/Inbox" }, foldersFailed: 2, rowsUnreadable: 9);

        Assert.Equal((0, 0, 0, null, 0, null, null), Tally(result, StoreA));
        Assert.Equal((8, 3, 2, null, 9, 1, null), Tally(result, store: null));
    }

    [Fact]
    public void TheSweptFolderListCap_MeasuresWhatIsINSCOPE_NotTheWholeSweep()
    {
        // Same family, one layer down: folderListOmitted said "the cap dropped the list"
        // whenever the WHOLE sweep exceeded the cap, including when the requested store
        // contributed nothing at all - a cap reported over a list that was never long.
        List<string> wide = new List<string>();
        for (int i = 0; i < MailService.SweptFolderListCap + 2; i++)
        {
            wide.Add(StoreB + "/Folder " + i.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        ComSweepResult result = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: wide.Count,
            foldersSkipped: 0,
            sweptFolders: wide,
            perStore: new[]
            {
                new ComStoreSweepCounters(StoreB, wide.Count, 0, 0, 0),
            });

        SweepInfo elsewhere = Applied(result, StoreA);
        Assert.Null(elsewhere.Folders);
        Assert.Null(elsewhere.FolderListOmitted);

        // And the real omission still reports itself.
        SweepInfo owner = Applied(result, StoreB);
        Assert.Null(owner.Folders);
        Assert.True(owner.FolderListOmitted);
    }

    // ====================================== (2) the frontier is measured over what is searched

    [Fact]
    public void AnUnscopedSearch_MeasuresTheFrontierOverTheWholeProfile()
    {
        Assert.Null(MailService.StalenessScopeFor(null));
    }

    [Fact]
    public void AStoreScopedSearch_MeasuresTheFrontierOverThatStore()
    {
        string prefix = "mapi16://{S-1-5-21-1-2-3-1001}/" + StoreA + "($abcd1234)";
        FolderScopeResolution resolution = FolderScopeResolver.ForPrimaryStore(prefix, folder: null, includeSubfolders: true);

        Assert.Equal(prefix, MailService.StalenessScopeFor(resolution));
    }

    [Fact]
    public void AFolderScopedSearch_MeasuresItOverTheSTORE_NotTheFolder()
    {
        // Deliberate, and the reason is what the number IS: an ingestion frontier. A store
        // indexes as its own subtree, so its newest item tracks how far ingestion has got;
        // a quiet Archive folder's newest item is old because nothing ARRIVES there, which
        // says nothing about the index - and scoping to it would widen that search's sweep
        // window to years of already-indexed mail.
        string prefix = "mapi16://{S-1-5-21-1-2-3-1001}/" + StoreA + "($abcd1234)";
        FolderScopeResolution resolution =
            FolderScopeResolver.ForPrimaryStore(prefix, "Archive/2019", includeSubfolders: true);

        Assert.Equal(prefix, MailService.StalenessScopeFor(resolution));
        Assert.NotEqual(resolution.Scope, MailService.StalenessScopeFor(resolution));
    }

    [Fact]
    public void ADelegateFolderScope_MeasuresItOverTheDelegateStoreRoot()
    {
        string root = "mapi16://{S-1-5-21-1-2-3-1001}/owner@example.com($abcd1234)/1/Delegate Name";
        FolderScopeResolution resolution = FolderScopeResolver.ForDelegateStore(
            root, "Postvak IN", includeSubfolders: false, comFolderPaths: new[] { "Postvak IN" });

        Assert.Equal(root, MailService.StalenessScopeFor(resolution));
    }

    // ============================================ (3) one window PER STORE, not one per search

    // THE DEFECT: (2) fixed the frontier for a STORE-SCOPED search only. An unscoped search
    // still opened ONE window from the profile-wide frontier - the newest instant ANY store
    // ingested - so a store lagging by hours was swept back only as far as the busiest
    // store's clock, and the rest of its gap sat in neither tier. Measured on this machine
    // the same day: two catalog stores, frontiers 11 minutes apart. Half a fix reads as a
    // whole one, so the half that had not landed was invisible.

    private static readonly DateTime NowUtc = new(2026, 08, 18, 12, 00, 00, DateTimeKind.Utc);

    [Fact]
    public void EachStoreIsSweptFromItsOwnFrontier_AndAnUnnamedStoreGetsTheFallback()
    {
        Dictionary<string, DateTime> windows = new(StringComparer.Ordinal)
        {
            [StoreA] = NowUtc.AddMinutes(-11),
            [StoreB] = NowUtc.AddHours(-9),
        };

        IReadOnlyDictionary<string, DateTime> resolved = OutlookComSession.NormalizeSweepWindows(windows);
        DateTime fallback = NowUtc.AddDays(-7);

        Assert.Equal(NowUtc.AddMinutes(-11), OutlookComSession.WindowFor(resolved, StoreA, fallback));
        Assert.Equal(NowUtc.AddHours(-9), OutlookComSession.WindowFor(resolved, StoreB, fallback));

        // The store nobody measured gets the WIDEST window, not the profile frontier: it is
        // the one store whose gap is unknown, so the narrow window is the wrong guess.
        Assert.Equal(fallback, OutlookComSession.WindowFor(resolved, StoreC, fallback));
    }

    [Fact]
    public void AWindowMatchesItsStore_CaseInsensitively_BecauseEverythingElseDoes()
    {
        // The map crosses a JSON boundary and comes back with an ORDINAL comparer whatever
        // the sender used. A miss here is silent: the store just gets the fallback window and
        // nothing in the payload says its own one was not applied.
        IReadOnlyDictionary<string, DateTime> resolved = OutlookComSession.NormalizeSweepWindows(
            new Dictionary<string, DateTime>(StringComparer.Ordinal) { ["Archive Old.PST"] = NowUtc.AddHours(-3) });

        Assert.Equal(NowUtc.AddHours(-3), OutlookComSession.WindowFor(resolved, "archive old.pst", NowUtc));
    }

    [Fact]
    public void TwoSpellingsOfOneStore_KeepTheEarlierWindow()
    {
        // They cannot both be that store's frontier, and the wider window is the one that
        // cannot hide mail.
        IReadOnlyDictionary<string, DateTime> resolved = OutlookComSession.NormalizeSweepWindows(
            new Dictionary<string, DateTime>(StringComparer.Ordinal)
            {
                ["Archive.pst"] = NowUtc.AddHours(-1),
                ["ARCHIVE.PST"] = NowUtc.AddHours(-6),
            });

        Assert.Equal(NowUtc.AddHours(-6), OutlookComSession.WindowFor(resolved, "Archive.pst", NowUtc));
    }

    [Fact]
    public void TheReportedWindow_IsTheWidestOneOpened_NotTheNarrowest()
    {
        // One number over a per-store decision. The earliest is the honest one: the claim it
        // supports - "the merged answer covers everything from here to now" - holds for every
        // store, because a store swept from a LATER start has its index covering the span in
        // front of that. The latest would understate coverage that was actually delivered.
        Dictionary<string, DateTime> windows = new(StringComparer.OrdinalIgnoreCase)
        {
            [StoreA] = NowUtc.AddMinutes(-11),
            [StoreB] = NowUtc.AddHours(-9),
        };

        Assert.Equal(NowUtc.AddHours(-9), MailService.WidestWindow(NowUtc.AddMinutes(-30), windows));

        // The fallback counts too - it is the window an undiscovered store gets.
        Assert.Equal(NowUtc.AddDays(-7), MailService.WidestWindow(NowUtc.AddDays(-7), windows));
    }

    [Fact]
    public void TheReportedWindow_CountsOnlyTheStoresTheSweepActuallyVisited()
    {
        // Before the sweep runs, the fallback has to be assumed to apply to SOMEONE, so the
        // planned widest window is 7 days on every unscoped search. On a fully catalogued
        // profile it applies to no one, and reporting the plan would say "swept back 7 days"
        // over a sweep that swept back eleven minutes.
        Dictionary<string, DateTime> windows = new(StringComparer.OrdinalIgnoreCase)
        {
            [SweepResults.IdOf(StoreA)] = NowUtc.AddMinutes(-11),
            [SweepResults.IdOf(StoreB)] = NowUtc.AddHours(-9),
            [SweepResults.IdOf(StoreC)] = NowUtc.AddMinutes(-40),
        };

        ComSweepResult visited = ThreeStores().ById();
        Assert.Equal(
            NowUtc.AddHours(-9),
            MailService.WindowActuallyUsed(visited, requestedStore: null, NowUtc.AddDays(-7), windows));

        // A store-scoped request reads ITS window out of a broad sweep, not the widest.
        Assert.Equal(
            NowUtc.AddMinutes(-11),
            MailService.WindowActuallyUsed(visited, new SweptStore(SweepResults.IdOf(StoreA)), NowUtc.AddDays(-7), windows));
    }

    [Fact]
    public void AStoreTheSweepVisitedWithNoWindowOfItsOwn_ReportsTheFallback()
    {
        // Which is the whole point of the fallback being the widest span rather than the
        // profile frontier: this is the store the index could not be asked about.
        ComSweepResult visited = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 4,
            foldersSkipped: 0,
            perStore: new[] { new ComStoreSweepCounters(StoreC, 4, 0, 0, 0) });

        Assert.Equal(
            NowUtc.AddDays(-7),
            MailService.WindowActuallyUsed(visited, requestedStore: null, NowUtc.AddDays(-7), null));
    }
}
