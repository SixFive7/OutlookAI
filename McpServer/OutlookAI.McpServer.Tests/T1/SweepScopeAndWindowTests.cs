// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The new-mail check of a search: what its <c>sweep</c> block says, and how far back the check reads, which is decided per
/// mailbox. That a search of one mailbox reads and counts that one alone is held by <see cref="TwoMailboxesOfOneNameTests"/>.
/// Whether the search may answer is not decided by the check but by the numbers of mails
/// (<see cref="SearchAnswerOrRefusalTests"/>), so a folder that failed can refuse it only when mail is missing.
/// </summary>
public sealed class SweepScopeAndWindowTests
{
    private const string StoreA = "alice@example.com";
    private const string StoreB = "bob@example.com";

    /// <summary>An archive: a data file without any of the default folders.</summary>
    private const string StoreC = "Archive Old.pst";

    /// <summary>The entry id each of the three goes by.</summary>
    private static string IdOf(string store) => "id of " + store;

    // ============================================ what the check tells of itself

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
            storesRead: new[] { IdOf(StoreA), IdOf(StoreB) },
            rowsUnreadable: 6);
    }

    private static SweepInfo Applied(ComSweepResult result)
    {
        SweepInfo info = new SweepInfo { Performed = true };
        MailService.ApplySweepCounters(info, result);
        return info;
    }

    [Fact]
    public void TheTally_IsWhatTheCheckCounted()
    {
        SweepInfo info = Applied(ThreeStores());

        Assert.Equal((6, 1, 1, 5, 6), (info.FoldersSwept, info.FoldersSkipped, info.FoldersFailed, info.FoldersAbsent, info.RowsUnreadable));
        Assert.Equal(6, info.Folders!.Count);
        Assert.Equal(new[] { StoreB + "/Inbox" }, info.ItemCappedFolders);

        // Nothing to tell is left out; no zero and no empty list stands in its place.
        SweepInfo nothing = Applied(new ComSweepResult(Array.Empty<ComMailBrief>(), foldersSwept: 0, foldersSkipped: 0));
        Assert.Null(nothing.FoldersAbsent);
        Assert.Null(nothing.Folders);
        Assert.Null(nothing.FolderListOmitted);
        Assert.Null(nothing.ItemCappedFolders);
    }

    [Theory]
    [InlineData(MailService.SweptFolderListCap, false)]
    [InlineData(MailService.SweptFolderListCap + 1, true)]
    public void TheListOfFolders_IsLeftOutPastItsLimit_AndTheAnswerSaysSo(int folders, bool omitted)
    {
        string[] swept = Enumerable.Range(0, folders).Select(i => StoreB + "/Folder " + i.ToString(CultureInfo.InvariantCulture)).ToArray();

        SweepInfo info = Applied(new ComSweepResult(Array.Empty<ComMailBrief>(), folders, 0, swept));

        Assert.Equal(omitted ? null : swept, info.Folders);
        Assert.Equal(omitted ? true : null, info.FolderListOmitted);
        Assert.Equal(folders, info.FoldersSwept);
    }

    // ============================================ how far back is measured over what is searched

    [Fact]
    public void AnUnscopedSearch_MeasuresTheFrontierOverTheWholeProfile()
    {
        Assert.Null(MailService.StalenessScopeFor(null));
    }

    [Fact]
    public void AStoreScopedSearch_MeasuresTheFrontierOverThatStore()
    {
        string prefix = "mapi16://{S-1-5-21-1-2-3-1001}/" + StoreA + "($abcd1234)";
        FolderScopeResolution resolution = FolderPathScopes.OfPrimary(prefix, folder: null, includeSubfolders: true);

        Assert.Equal(prefix, MailService.StalenessScopeFor(resolution));
    }

    [Fact]
    public void AFolderScopedSearch_MeasuresItOverTheSTORE_NotTheFolder()
    {
        // The store and not the folder, because the newest mail in the index says how far the index has come. Nothing
        // arrives in an old archive folder, so its newest mail is old, and the check would read years of mail that the
        // index already has.
        string prefix = "mapi16://{S-1-5-21-1-2-3-1001}/" + StoreA + "($abcd1234)";
        FolderScopeResolution resolution =
            FolderPathScopes.OfPrimary(prefix, "Archive/2019", includeSubfolders: true);

        Assert.Equal(prefix, MailService.StalenessScopeFor(resolution));
        Assert.NotEqual(resolution.Scope, MailService.StalenessScopeFor(resolution));
    }

    [Fact]
    public void ADelegateFolderScope_MeasuresItOverTheDelegateStoreRoot()
    {
        string root = "mapi16://{S-1-5-21-1-2-3-1001}/owner@example.com($abcd1234)/1/Delegate Name";
        FolderScopeResolution resolution = FolderPathScopes.OfDelegate(
            root, "Postvak IN", includeSubfolders: false, comFolderPaths: new[] { "Postvak IN" });

        Assert.Equal(root, MailService.StalenessScopeFor(resolution));
    }

    // ============================================ how far back is measured for each mailbox by itself

    // Each store is read from the newest mail the index has of it. One moment for all stores would be that of the
    // busiest store: mail that came into another one since its own newest indexed mail would be found neither in the
    // index nor by the check.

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

        // Nobody knows how far the index is with this store, so it gets the widest window.
        Assert.Equal(fallback, OutlookComSession.WindowFor(resolved, StoreC, fallback));
    }

    [Fact]
    public void AWindowMatchesItsStore_CaseInsensitively_BecauseEverythingElseDoes()
    {
        // The dictionary comes out of JSON and no longer ignores capitals. A store that is not found gets the other
        // window, and nothing in the answer says so.
        IReadOnlyDictionary<string, DateTime> resolved = OutlookComSession.NormalizeSweepWindows(
            new Dictionary<string, DateTime>(StringComparer.Ordinal) { ["Archive Old.PST"] = NowUtc.AddHours(-3) });

        Assert.Equal(NowUtc.AddHours(-3), OutlookComSession.WindowFor(resolved, "archive old.pst", NowUtc));
    }

    [Fact]
    public void TwoSpellingsOfOneStore_KeepTheEarlierWindow()
    {
        // They cannot both be right, and the wider window cannot hide mail.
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
        // One moment stands for all stores. The earliest holds for each: a store read from a later moment has its mail
        // before that in the index.
        Dictionary<string, DateTime> windows = new(StringComparer.OrdinalIgnoreCase)
        {
            [StoreA] = NowUtc.AddMinutes(-11),
            [StoreB] = NowUtc.AddHours(-9),
        };

        Assert.Equal(NowUtc.AddHours(-9), MailService.WidestWindow(NowUtc.AddMinutes(-30), windows));

        // It counts the window too of a store without a moment of its own.
        Assert.Equal(NowUtc.AddDays(-7), MailService.WidestWindow(NowUtc.AddDays(-7), windows));
    }

    [Fact]
    public void TheReportedWindow_CountsOnlyTheStoresTheSweepActuallyVisited()
    {
        // Before the check has run, the widest window has to count, because some store may need it. Told afterwards, it
        // would say "seven days" of a check that read eleven minutes back. A mailbox the check did not reach does not
        // count either, although its window is the widest here.
        Dictionary<string, DateTime> windows = new(StringComparer.OrdinalIgnoreCase)
        {
            [IdOf(StoreA)] = NowUtc.AddMinutes(-11),
            [IdOf(StoreB)] = NowUtc.AddHours(-9),
            [IdOf(StoreC)] = NowUtc.AddDays(-3),
        };

        ComSweepResult visited = ThreeStores();
        Assert.Equal(
            NowUtc.AddHours(-9),
            MailService.WindowActuallyUsed(visited, NowUtc.AddDays(-7), windows));

        // A check that read no mailbox has no window to tell.
        ComSweepResult nothing = new ComSweepResult(Array.Empty<ComMailBrief>(), foldersSwept: 0, foldersSkipped: 12);
        Assert.Null(MailService.WindowActuallyUsed(nothing, NowUtc.AddDays(-7), windows));
    }

    [Fact]
    public void AStoreTheSweepVisitedWithNoWindowOfItsOwn_ReportsTheFallback()
    {
        // This is a store that the index could not be asked about.
        ComSweepResult visited = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 4,
            foldersSkipped: 0,
            storesRead: new[] { IdOf(StoreC) });

        Assert.Equal(
            NowUtc.AddDays(-7),
            MailService.WindowActuallyUsed(visited, NowUtc.AddDays(-7), null));
    }
}
