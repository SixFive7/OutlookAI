using System.Reflection;
using System.Runtime.InteropServices;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Question 243 (b), (c) and (d), decided 2026-11-30, from the service's side: a store Outlook cannot open is left out of
/// what is worked with and told about where it matters - list_accounts, an unscoped search, list_folders, a store_id or
/// folder ID nothing has, and outlook_health's own words - and a located search hit is re-opened in the store it was
/// found in, with no second walk over the store list.
/// <para>
/// No Outlook and no mailbox: the session is the shared stand-in, answering the store list the COM session now gives
/// when a store would not open - that store under its label, with what it answered. Health's own store probe needs a
/// running Outlook and is not reached here; what it says is pinned through the pure pieces it is built from.
/// </para>
/// </summary>
public sealed class UnopenedStoreReportingTests
{
    private const string Shared = "shared@example.com";

    /// <summary>The profile: Alice's mailbox, which opens, and store 2, which answers MAPI_E_LOGON_FAILED.</summary>
    private static readonly ComStoreDetail[] Listing =
    {
        new ComStoreDetail(AliceMailbox.Store, "store-alice", 0, true, profilePosition: 1),
        OutlookComSession.UnopenedStoreDetail(2, "COMException 0x80040111"),
    };

    private static readonly ComAccountInfo[] Accounts =
    {
        new ComAccountInfo(AliceMailbox.Store, "Alice", AliceMailbox.Store, "store-alice"),
        new ComAccountInfo(Shared, "Shared", null, null, deliveryStoreOpenFailure: "COMException 0x80040111"),
    };

    // ============================================================== list_accounts

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ListAccounts_ListsAStoreThatWouldNotOpen_WithWhatItAnswered_AndWhoseMailboxItIs()
    {
        IOutlookSession session = StandInSession.Create(
            Listing, script: s => s.Answering(nameof(IOutlookSession.GetAccounts), _ => (IReadOnlyList<ComAccountInfo>)Accounts));
        using MailService service = new MailService(new DirectGateway(session), null, AliceMailbox.Index());

        AccountsOutcome outcome = service.ListAccounts();

        StoreView unopened = Assert.Single(outcome.Stores, s => s.OpenFailure != null);
        Assert.Equal("(store 2, would not open)", unopened.DisplayName);
        Assert.True(unopened.NameUnreadable);
        Assert.Null(unopened.StoreId);
        Assert.Null(unopened.InLocalIndex);
        Assert.Contains("MAPI_E_LOGON_FAILED", unopened.OpenFailure, StringComparison.Ordinal);
        Assert.Equal(Shared, unopened.MailboxOfAccount);

        StoreView alice = Assert.Single(outcome.Stores, s => s.OpenFailure == null);
        Assert.Equal(AliceMailbox.Store, alice.DisplayName);
        Assert.NotNull(alice.StoreId);
        Assert.Null(alice.MailboxOfAccount);
    }

    // ============================================================== store_id and folder ID refusals

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AStoreIdNoStoreHas_IsRefused_SayingItMayBeTheStoreThatWouldNotOpen()
    {
        string unknownId = OutlookIds.StoreIdOf(null, "0000000038A1BB1005E5101AA1BB08002B2A56C2")!;
        using MailService service = new MailService(new DirectGateway(StandInSession.Create(Listing)), null, AliceMailbox.Index());

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.ListFolders(unknownId));

        Assert.Contains("No store in this Outlook profile has the ID", refused.Message, StringComparison.Ordinal);
        Assert.Contains("Store 2 (of 2) of the profile would not open", refused.Message, StringComparison.Ordinal);
        Assert.Contains("MAPI_E_LOGON_FAILED", refused.Message, StringComparison.Ordinal);
        Assert.Contains("the ID may be that store's", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AStoreIdOfAStoreThatOpened_StillResolves_BesideAStoreThatWouldNot()
    {
        // The bug's second half on master: one store that would not open made the store list throw, and in a server
        // that had never listed its stores every store_id was refused. The list now arrives, and the IDs in it work.
        IOutlookSession session = StandInSession.Create(Listing, script: s => s.Answering(
            nameof(IOutlookSession.ListFolders),
            _ => new ComFolderTree(Array.Empty<ComFolderInfo>())));
        using MailService service = new MailService(new DirectGateway(session), null, AliceMailbox.Index());

        FoldersOutcome outcome = service.ListFolders(TestFolders.StoreId(AliceMailbox.Store));

        Assert.Empty(outcome.Stores);
    }

    [Fact]
    public void AFolderIdNothingOpens_SaysTheFolderMayBeInAStoreThatWouldNotOpen()
    {
        string message = MailService.DescribeFolderNotOpened("folder_id", "F123", "FolderNotFound", Listing);

        Assert.StartsWith("No folder in this Outlook profile has the ID 'F123'", message, StringComparison.Ordinal);
        Assert.Contains("Store 2 (of 2) of the profile would not open", message, StringComparison.Ordinal);
        Assert.Contains("The folder may be in it", message, StringComparison.Ordinal);

        // And says nothing of the kind while every store opened.
        Assert.DoesNotContain("would not open", MailService.DescribeFolderNotOpened("folder_id", "F123", "FolderNotFound", Listing.Take(1).ToList()), StringComparison.Ordinal);
    }

    // ============================================================== an unscoped search

    [Fact]
    public void AnUnscopedSearch_SaysWhichStoreItCouldNotCheckLive_AndAStoreScopedOneDoesNot()
    {
        ComSweepResult sweep = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 4,
            foldersSkipped: 4,
            perStore: new[]
            {
                new ComStoreSweepCounters(AliceMailbox.Store, 4, 0, 0, 0),
                new ComStoreSweepCounters("(store 2, would not open)", 0, 4, 0, 0),
            },
            storesUnopened: new[] { "(store 2, would not open): " + StoreOpenFailures.Describe("COMException 0x80040111") });

        SweepInfo all = new SweepInfo();
        MailService.ApplySweepCounters(all, sweep, null);
        Assert.Equal(sweep.StoresUnopened, all.StoresUnopened);
        Assert.Equal(4, all.FoldersSkipped);

        SweepInfo alice = new SweepInfo();
        MailService.ApplySweepCounters(alice, sweep.ById(), new SweptStore(SweepResults.IdOf(AliceMailbox.Store)));
        Assert.Null(alice.StoresUnopened);
        Assert.Equal(0, alice.FoldersSkipped);

        string advice = MailService.DescribeUnopenedStores(all.StoresUnopened)!;
        Assert.StartsWith("INCOMPLETE RESULTS - TELL THE USER: 1 store(s) of this profile would not open", advice, StringComparison.Ordinal);
        Assert.Contains("MAPI_E_LOGON_FAILED", advice, StringComparison.Ordinal);
        Assert.Null(MailService.DescribeUnopenedStores(null));
    }

    // ============================================================== list_folders

    [Fact]
    public void ListFolders_SaysWhichStoresTreesAreMissing()
    {
        ComFolderTree tree = new ComFolderTree(
            new[] { new ComFolderInfo(AliceMailbox.Store, "Inbox", "Inbox", 1, 0, 0) },
            storesUnopened: new[] { new ComStoreRoot("(store 2, would not open)", null, null, nameUnreadable: true, openFailure: "COMException 0x80040111") });

        FoldersOutcome outcome = MailService.PageFolders(tree, 0);

        string line = Assert.Single(outcome.StoresUnopened!);
        Assert.StartsWith("(store 2, would not open): Outlook could not log on to it", line, StringComparison.Ordinal);
        Assert.Contains(outcome.Advice!, a => a.StartsWith("INCOMPLETE LISTING - 1 store(s) would not open", StringComparison.Ordinal));

        FoldersOutcome whole = MailService.PageFolders(new ComFolderTree(tree.Folders), 0);
        Assert.Null(whole.StoresUnopened);
        Assert.Null(whole.Advice);
    }

    [Fact]
    public void FindFolder_SaysAFolderInAStoreThatWouldNotOpenIsNotListed()
    {
        ComFolderTree tree = new ComFolderTree(
            new[] { new ComFolderInfo(AliceMailbox.Store, "Inbox", "Inbox", 1, 0, 0) },
            storesUnopened: new[] { new ComStoreRoot("(store 2, would not open)", null, null, nameUnreadable: true, openFailure: "COMException 0x80040111") });

        FindFolderOutcome found = MailService.MatchFolders(tree, "Projects", Listing);

        Assert.Empty(found.Candidates);
        string line = Assert.Single(found.StoresUnopened!);
        Assert.StartsWith("(store 2, would not open): Outlook could not log on to it", line, StringComparison.Ordinal);
        Assert.Contains(found.Advice!, a => a.StartsWith("1 store(s) would not open, so a folder in it is not listed", StringComparison.Ordinal));

        FindFolderOutcome whole = MailService.MatchFolders(new ComFolderTree(tree.Folders), "Inbox", Listing);
        Assert.Null(whole.StoresUnopened);
        Assert.Null(whole.Advice);
    }

    // ============================================================== health's words

    [Fact]
    public void HealthSays_DidNotAnswer_OnlyForAWaitItGaveUpOn()
    {
        string waited = MailService.DescribeStoreProbeFailure(new TimeoutException("budget"), 5000);
        Assert.StartsWith("Outlook is running but did not answer within 5s when asked for its stores", waited, StringComparison.Ordinal);

        // A probe that waited behind an earlier request says that, and never that Outlook did not answer.
        string busy = MailService.DescribeStoreProbeFailure(new OutlookBusyException("GetStoreDetails", "TryCreateNewDraft", 5_000), 5000);
        Assert.DoesNotContain("did not answer", busy, StringComparison.Ordinal);
        Assert.Contains("'TryCreateNewDraft'", busy, StringComparison.Ordinal);

        // Nor does it send the agent to search for an answer at once: that waits for its turn behind the same request.
        Assert.EndsWith("search answers too, but waits for its turn as well.", busy, StringComparison.Ordinal);
        Assert.EndsWith("search answers too, but waits for its turn as well.", OutlookBusyException.AgentAdvice, StringComparison.Ordinal);

        // What master said for everything, a failure that answered at once included.
        string failed = MailService.DescribeStoreProbeFailure(new COMException("logon failed", unchecked((int)0x80040111)), 5000);
        Assert.DoesNotContain("did not answer", failed, StringComparison.Ordinal);
        Assert.DoesNotContain("may be busy", failed, StringComparison.Ordinal);
        Assert.Contains("could not read its store list", failed, StringComparison.Ordinal);
        Assert.Contains("MAPI_E_LOGON_FAILED", failed, StringComparison.Ordinal);

        string unavailable = MailService.DescribeStoreProbeFailure(new OutlookUnavailableException("not attached"), 5000);
        Assert.StartsWith("Outlook is running but OutlookAI could not attach to it to read its store list (not attached)", unavailable, StringComparison.Ordinal);

        // Anything else is said by its type and what it said, the same way the store_id refusal says it.
        Assert.Equal(
            "Outlook is running but OutlookAI could not read its store list: InvalidOperationException: broken. Search still returns indexed results meanwhile.",
            MailService.DescribeStoreProbeFailure(new InvalidOperationException("broken."), 5000));
        Assert.Equal(
            "Outlook's store list could not be read (InvalidOperationException: broken)",
            MailService.DescribeStoreListUnavailable(new InvalidOperationException("broken.")));
    }

    [Fact]
    public void HealthNamesAStoreThatWouldNotOpen_ApartFromOutlookNotAnswering()
    {
        IReadOnlyList<StoreNotOpenedView> views = MailService.DescribeStoresNotOpened(Listing, Accounts)!;

        StoreNotOpenedView view = Assert.Single(views);
        Assert.Equal(2, view.Position);
        Assert.Equal("(store 2, would not open)", view.Store);
        Assert.Equal("COMException 0x80040111", view.Failure);
        Assert.Contains("MAPI_E_LOGON_FAILED", view.Reason, StringComparison.Ordinal);
        Assert.Equal(Shared, view.MailboxOfAccount);
        Assert.Null(MailService.DescribeStoresNotOpened(Listing.Take(1).ToList(), Accounts));
    }

    [Fact]
    public void AStoreIdRefusalWithNoStoreList_SaysWhatFailed_NotThatOutlookIsNotAnswering()
    {
        Assert.Equal(
            "Outlook did not answer when asked for its stores (TimeoutException)",
            MailService.DescribeStoreListUnavailable(new TimeoutException()));
        Assert.Equal(
            "Outlook did not answer when asked for its stores (it is still working on an earlier call of this server)",
            MailService.DescribeStoreListUnavailable(new OutlookBusyException("GetStoreDetails", "TryCreateNewDraft", 5_000)));
        string failed = MailService.DescribeStoreListUnavailable(new COMException("x", unchecked((int)0x8004011D)));
        Assert.StartsWith("Outlook's store list could not be read (", failed, StringComparison.Ordinal);
        Assert.Contains("MAPI_E_FAILONEPROVIDER", failed, StringComparison.Ordinal);
        Assert.Equal(
            "Outlook is not answering - it is not running or could not be reached (not attached)",
            MailService.DescribeStoreListUnavailable(new OutlookUnavailableException("not attached.")));
    }

    // ============================================================== a located hit (243 (c))

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ALocatedHit_IsReopenedInTheStoreItWasFoundIn_NotLookedUpAgainByName()
    {
        // The store list says Alice's store is "store-alice"; the folder the hit was found in says it is
        // "STORE-OF-THE-FOLDER". The read must use the second: it was the store the item was just opened in. The old
        // code looked the store up again by its display name in the store list - a walk one store that would not
        // open was enough to fail, and which this test makes fail outright once the search is done.
        bool listingFails = false;
        string? readWithStore = null;
        MethodInfo readItem = typeof(IOutlookSession).GetMethod(nameof(IOutlookSession.TryReadItem))!;
        IOutlookSession session = StandInSession.Create(
            AliceMailbox.ProfileStores,
            AliceMailbox.EmptySweep,
            s => s
                .Answering(nameof(IOutlookSession.GetStoreDetails), _ => listingFails
                    ? throw new COMException("logon failed", unchecked((int)0x80040111))
                    : TestFolders.WithRoots(AliceMailbox.ProfileStores))
                .Answering(nameof(IOutlookSession.TryResolveByPath), _ =>
                    new ComOpenResult("LOCATED1", "a located hit", AliceMailbox.Frontier.AddHours(-1), 43, storeId: "STORE-OF-THE-FOLDER"))
                .Answering(nameof(IOutlookSession.TryReadItem), args =>
                {
                    readWithStore = args?[1] as string;
                    ProxyArgs.SetOut(readItem, args, "error", ComErrorTokens.ItemNotFound);
                    return null;
                }));
        using MailService service = new MailService(
            new DirectGateway(session), null, AliceMailbox.OnlyAliceIndexed(new[] { IndexRow() }));

        string hitId = service.Search(new SearchRequest { Query = "located", Top = 25, SnippetChars = 0 }).Hits
            .Single(h => h.Store == AliceMailbox.Store).Id!;
        listingFails = true;

        InvalidOperationException notThere = Assert.Throws<InvalidOperationException>(() => service.Read(hitId));

        Assert.Equal("STORE-OF-THE-FOLDER", readWithStore);
        Assert.Contains(ComErrorTokens.ItemNotFound, notThere.Message, StringComparison.Ordinal);
    }

    private static IReadOnlyDictionary<string, object?> IndexRow()
    {
        return new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = AliceMailbox.StorePrefix + "/0/Inbox/located-hit",
            ["System.Kind"] = new[] { "email" },
            ["System.Message.DateReceived"] = AliceMailbox.Frontier.AddHours(-1),
            ["System.Subject"] = "a located hit",
            ["System.Size"] = 2048L,
        };
    }
}
