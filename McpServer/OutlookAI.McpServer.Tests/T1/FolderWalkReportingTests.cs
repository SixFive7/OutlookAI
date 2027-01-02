// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Globalization;

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The list of mailboxes and the folder walk lose nothing without a word. A store that gives no name is listed under a label,
/// and a walk that stopped at its bound or met a folder that does not open says so. Without this an AI takes a short listing
/// for the whole profile.
/// <para>
/// The tests drive the real <see cref="MailService"/>, its paging and its advice, over a stand-in Outlook session. What they
/// cannot make is the failing read itself; <see cref="FolderWalkTests"/> holds the walk. A search meets the same two through
/// the count of its mails (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// </summary>
public sealed class FolderWalkReportingTests
{
    private const string DelegateStore = "Shared Mailbox";
    private const string NamedStore = "Store A";

    /// <summary>The label the COM layer gives the second store of a profile when it will not name it.</summary>
    private static readonly string Unnamed = StoreNaming.LabelForUnnamedStore(2);

    // ============================================================ a store without a name

    [Fact]
    public void AnUnnameableStore_IsListed_UnderALabelThatSaysWhatItIs()
    {
        // Left out, its whole folder tree would be missing from list_folders with nothing to say so.
        using MailService service = Service(Tree(
            new[] { Folder(NamedStore, "Inbox"), Folder(Unnamed, "Inbox"), Folder(Unnamed, "Archive") },
            storesUnnamed: 1));

        FoldersOutcome outcome = service.ListFolders();

        StoreFoldersView labelled = outcome.Stores.Single(s => s.Store == Unnamed);
        Assert.True(labelled.NameUnreadable);
        Assert.Equal(2, labelled.Folders.Count);
        Assert.Null(outcome.Stores.Single(s => s.Store == NamedStore).NameUnreadable);
        Assert.Equal(1, outcome.StoresUnnamed);
        Assert.Equal(3, outcome.FolderTotal);
    }

    [Fact]
    public void TheLabel_IsAdvertisedAsOnlyForReading_AndTheStoreIdAsTheAddress()
    {
        // An AI could read the label as a store name and pass it back. A store is addressed by its storeId, which one without a
        // name has like any other, so the answer says that the label is only for reading.
        using MailService service = Service(Tree(new[] { Folder(Unnamed, "Inbox") }, storesUnnamed: 1));

        FoldersOutcome outcome = service.ListFolders();

        Assert.Contains(
            outcome.Advice!,
            a => a.Contains("would not report a display name", StringComparison.Ordinal)
                && a.Contains("storeId addresses it", StringComparison.Ordinal)
                && a.Contains("only something to read", StringComparison.Ordinal));
    }

    [Fact]
    public void AStoreIdNoStoreHas_IsRefused_NamingEveryStoreWithItsId_EvenOneWithoutAName()
    {
        // The refusal lists every store with its ID, also the one without a name.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }));

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.ListFolders(TestFolders.StoreId("typo")));

        Assert.Contains("No store in this Outlook profile has the ID", refused.Message, StringComparison.Ordinal);
        Assert.Contains("'" + NamedStore + "' (" + TestFolders.StoreId(NamedStore) + ")", refused.Message, StringComparison.Ordinal);
        Assert.Contains("(" + TestFolders.StoreId(Unnamed) + ")", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreScopedListing_AddressesAStoreWithoutAName_ByItsId()
    {
        using MailService service = Service(Tree(new[] { Folder(Unnamed, "Inbox") }, storesUnnamed: 1));

        FoldersOutcome outcome = service.ListFolders(TestFolders.StoreId(Unnamed));

        StoreFoldersView store = Assert.Single(outcome.Stores);
        Assert.True(store.NameUnreadable);
        Assert.Contains(outcome.Advice!, a => a.Contains("storeId addresses it", StringComparison.Ordinal));
    }

    [Fact]
    public void TheLabel_IsStablePerProfilePosition()
    {
        Assert.Equal("(unnamed store 1)", StoreNaming.LabelForUnnamedStore(1));
        Assert.Equal("(unnamed store 17)", StoreNaming.LabelForUnnamedStore(17));

        // Counted from 1, because Namespace.Stores is. Otherwise two code paths could give two stores the same label.
        Assert.Throws<ArgumentOutOfRangeException>(() => StoreNaming.LabelForUnnamedStore(0));
    }

    // ====================================================== a walk that stopped early

    [Fact]
    public void AWalkStoppedByItsCap_ReportsTruncated()
    {
        // The page holds everything the walk found, so by itself it looks complete. What the walk did not reach has to be said.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }, walkCapReached: true));

        FoldersOutcome outcome = service.ListFolders();

        Assert.True(outcome.Truncated);
        Assert.True(outcome.WalkCapReached);
        Assert.Null(outcome.FoldersNotRead);
    }

    [Fact]
    public void AWalkStoppedByItsCap_OffersNoContinuation_BecauseNoneExists()
    {
        // Another walk reads the same folders and stops at the same place, so a nextOffset could not work. The advice names the
        // way that does: a narrower walk.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }, walkCapReached: true));

        FoldersOutcome outcome = service.ListFolders();

        Assert.Null(outcome.NextOffset);
        Assert.Contains(
            outcome.Advice!,
            a => a.Contains("INCOMPLETE LISTING", StringComparison.Ordinal)
                && a.Contains("Paging cannot reach them", StringComparison.Ordinal)
                && a.Contains(MailService.FolderWalkAbsoluteCap.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal));
    }

    [Fact]
    public void AFolderThatDidNotOpen_IsNamed_InTheListingAndInFindFolder()
    {
        ComFolderTree tree = new ComFolderTree(
            new[] { Folder(NamedStore, "Inbox") }, notRead: new[] { new ComNotRead(NamedStore, "Projects", "Outlook does not open a folder in it") });
        using MailService service = Service(tree);

        FoldersOutcome outcome = service.ListFolders();
        Assert.True(outcome.Truncated);
        Assert.Null(outcome.NextOffset);
        Assert.Null(outcome.WalkCapReached);
        NotReadView named = Assert.Single(outcome.FoldersNotRead!);
        Assert.Equal((NamedStore, "Projects", "Outlook does not open a folder in it"), (named.Store, named.Folder, named.Reason));
        Assert.Contains(outcome.Advice!, a => a.Contains("INCOMPLETE LISTING", StringComparison.Ordinal) && a.Contains("did not open a folder", StringComparison.Ordinal));

        FindFolderOutcome found = service.FindFolder("2026");
        Assert.Equal("Projects", Assert.Single(found.FoldersNotRead!).Folder);
        Assert.Contains(found.Advice!, a => a.Contains("can be missing here", StringComparison.Ordinal));
        FindFolderOutcome whole = MailService.MatchFolders(new ComFolderTree(tree.Folders), "2026", null);
        Assert.Null(whole.FoldersNotRead);

        // A folder that was not read can be the one asked for, so the way to make it is offered only where all were.
        Assert.Contains(whole.Advice!, a => a.Contains("create_folder", StringComparison.Ordinal));
        Assert.DoesNotContain(found.Advice!, a => a.Contains("create_folder", StringComparison.Ordinal));
        Assert.DoesNotContain(
            MailService.MatchFolders(new ComFolderTree(tree.Folders, walkCapReached: true), "2026", null).Advice!,
            a => a.Contains("create_folder", StringComparison.Ordinal));
    }

    [Fact]
    public void ACompleteWalk_RaisesNothing()
    {
        // A listing that lost nothing stays silent, or nobody reads the warning on the day it matters.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }));

        FoldersOutcome outcome = service.ListFolders();

        Assert.False(outcome.Truncated);
        Assert.Null(outcome.WalkCapReached);
        Assert.Null(outcome.FoldersNotRead);
        Assert.Null(outcome.StoresUnnamed);
        Assert.Null(outcome.Advice);
    }

    [Fact]
    public void APageableRemainderStillPages_EvenWhenTheWalkWasAlsoCut()
    {
        // Folders past this page are reached by offset, folders past the walk's bound are not, and an answer can lack both.
        FoldersOutcome outcome = MailService.PageFolders(new ComFolderTree(Folders(NamedStore, 1000), walkCapReached: true), offset: 0);

        Assert.True(outcome.Truncated);
        Assert.Equal(Assert.Single(outcome.Stores).Folders.Count, outcome.NextOffset);
        Assert.True(outcome.WalkCapReached);
    }

    [Fact]
    public void TheListingAdvice_IsPureAndSaysOneThingPerHole()
    {
        Assert.Null(MailService.DescribeFolderListingCoverage(false, 0, 0));

        IReadOnlyList<string> all = MailService.DescribeFolderListingCoverage(true, 1, 2)!;
        Assert.Equal(3, all.Count);
    }

    [Fact]
    public void FindFolder_SaysInPlainWords_ThatThereAreMoreFoldersThanItLooksThrough()
    {
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }, walkCapReached: true));

        string said = Assert.Single(service.FindFolder("Inbox").Advice!);

        Assert.Equal("There are more folders than find_folder looks through, so a matching one can be missing here: narrow it with store_id.", said);
    }

    [Fact]
    public void ThePagesAfterTheFirst_WalkNothing_UntilSomethingCanHaveChanged()
    {
        int walks = 0;
        ComFolderTree tree = Tree(Folders(NamedStore, 1000));
        DirectGateway gateway = new DirectGateway(StandInSession.Create(Stores, standIn => standIn
            .Answering(nameof(IOutlookSession.ListFolders), _ =>
            {
                walks++;
                return tree;
            })
            .Answering(nameof(IOutlookSession.TryCreateFolder), _ => null)));
        using MailService service = new MailService(gateway, null, new StubIndexClient(Array.Empty<string>(), AliceMailbox.Frontier));

        int Walks(Func<FoldersOutcome> list, out FoldersOutcome page)
        {
            int before = walks;
            page = list();
            return walks - before;
        }

        Assert.Equal(1, Walks(() => service.ListFolders(), out FoldersOutcome first));
        Assert.Equal(0, Walks(() => service.ListFolders(offset: first.NextOffset!.Value), out FoldersOutcome second));
        Assert.Equal(0, Walks(() => service.ListFolders(offset: second.NextOffset!.Value), out FoldersOutcome third));
        Assert.Null(third.NextOffset);
        Assert.Equal(tree.Folders.Select(f => f.Path), new[] { first, second, third }.SelectMany(p => p.Stores).SelectMany(s => s.Folders).Select(f => f.Path));

        // The first page again, another store, a new folder and an Outlook that ended: each is walked anew.
        int next = first.NextOffset!.Value;
        Assert.Equal(1, Walks(() => service.ListFolders(), out _));
        Assert.Equal(1, Walks(() => service.ListFolders(TestFolders.StoreId(NamedStore), next), out _));
        Assert.Equal(0, Walks(() => service.ListFolders(TestFolders.StoreId(NamedStore), next), out _));
        Assert.Throws<OperationOutcomeException>(() => service.CreateFolder(TestFolders.FolderId(NamedStore, "Inbox"), "New"));
        Assert.Equal(1, Walks(() => service.ListFolders(TestFolders.StoreId(NamedStore), next), out _));
        gateway.SayOutlookIsGone();
        Assert.Equal(1, Walks(() => service.ListFolders(TestFolders.StoreId(NamedStore), next), out _));
    }

    [Fact]
    public void TwoListingsInTurns_EachGoOnInTheirOwn_AndAPageFromANewWalkSaysSo()
    {
        List<string> walked = new();
        ComFolderTree everything = Tree(Folders(NamedStore, 1000));
        DirectGateway gateway = new DirectGateway(StandInSession.Create(Stores, standIn => standIn
            .Answering(nameof(IOutlookSession.ListFolders), args =>
            {
                walked.Add((string?)args![0] ?? "everything");
                return everything;
            })));
        using MailService service = new MailService(gateway, null, new StubIndexClient(Array.Empty<string>(), AliceMailbox.Frontier));
        int next = service.ListFolders().NextOffset!.Value;
        string store = TestFolders.StoreId(NamedStore);
        _ = service.ListFolders(store);

        Assert.Null(service.ListFolders(offset: next).Advice);
        Assert.Null(service.ListFolders(store, next).Advice);
        Assert.Equal(2, walked.Count);

        gateway.SayOutlookIsGone();
        string said = Assert.Single(service.ListFolders(offset: next).Advice!);
        Assert.Contains("is not kept any more, so this page is from a new one", said, StringComparison.Ordinal);
        Assert.Contains("start again at offset 0", said, StringComparison.Ordinal);
    }

    // ================================================ a shared mailbox's folder, matched by its name

    [Fact]
    public void ANameListFromACutWalk_IsMarked_SoThatNoQueryIsBoundByIt()
    {
        // The index files a shared mailbox's folders flat, by name. A folder the walk did not reach is missing in the list, and a
        // query bound by the list would leave its mail out. So the list is marked.
        const string Root = AliceMailbox.StorePrefix + "/1/" + DelegateStore;
        string[] tree = { "Archive", "Archive/2024", "Archive/2025" };

        FolderScopeResolution complete = FolderPathScopes.OfDelegate(Root, "Archive", includeSubfolders: true, tree, false);
        FolderScopeResolution cut = FolderPathScopes.OfDelegate(Root, "Archive", includeSubfolders: true, tree, true);

        Assert.Equal((complete.Kind, complete.Scope), (cut.Kind, cut.Scope));
        Assert.Equal(complete.FolderPaths, cut.FolderPaths);
        Assert.Equal((false, true), (complete.FolderTreeTruncated, cut.FolderTreeTruncated));
    }

    [Fact]
    public void AFolderWhoseNameHoldsASlash_IsCountedAndAskedForByItsWholeName()
    {
        // Archive > "2024/25" and Archive > 2024 > 25 print the same path. The index files them as "2024/25" and "25".
        MailboxToJudge mailbox = new() { Name = DelegateStore, FiledAs = DelegateStore };

        Assert.Equal(DelegateStore + "/2024/25", mailbox.IndexPathOf(new OutlookFolderCount("Archive/2024/25", "2024/25", "AA01", 1)));
        Assert.Equal(DelegateStore + "/25", mailbox.IndexPathOf(new OutlookFolderCount("Archive/2024/25", "25", "AA02", 1)));
    }

    [Fact]
    public void SiblingOrder_IsByNameThenByCollectionPosition_SoTwoWalksCannotDisagree()
    {
        // Microsoft documents no order for Folder.Folders, so the pages of list_folders rest on this comparison alone.
        List<(string Name, int Index)> siblings = new List<(string, int)>
        {
            ("Zebra", 1),
            ("archive", 2),
            ("Archive", 3),
            ("Inbox", 4),
        };

        siblings.Sort(OutlookComSession.CompareSiblings);

        Assert.Equal(
            new[] { "archive", "Archive", "Inbox", "Zebra" },
            siblings.Select(s => s.Name).ToArray());

        // Two siblings may share a name. Without a second key the two could change places between two pages, so that one is
        // shown twice and the other never.
        Assert.True(OutlookComSession.CompareSiblings(("Archive", 2), ("Archive", 3)) < 0);
        Assert.True(OutlookComSession.CompareSiblings(("Archive", 3), ("archive", 2)) > 0);
        Assert.Equal(0, OutlookComSession.CompareSiblings(("Archive", 3), ("archive", 3)));
    }

    // ================================================================== fixtures

    private static ComFolderInfo Folder(string store, string path)
    {
        return new ComFolderInfo(store, path, path, 1, 0);
    }

    private static IReadOnlyList<ComFolderInfo> Folders(string store, int count)
    {
        return Enumerable.Range(0, count).Select(i => Folder(store, "F" + i.ToString("D5", CultureInfo.InvariantCulture))).ToList();
    }

    private static ComFolderTree Tree(
        IReadOnlyList<ComFolderInfo> folders,
        bool walkCapReached = false,
        int storesUnnamed = 0)
    {
        return new ComFolderTree(
            folders, walkCapReached, storesUnnamed,
            folders.Select(f => f.StoreDisplayName).Distinct().Select(name => new ComStoreRoot(name, null, null, nameUnreadable: name == Unnamed)).ToList());
    }

    private static readonly ComStoreDetail[] Stores =
    {
        new ComStoreDetail(NamedStore, "store-a", 0, true),
        new ComStoreDetail(Unnamed, "store-unnamed", 3, null, nameUnreadable: true),
        new ComStoreDetail(DelegateStore, "store-delegate", 1, true),
    };

    private static MailService Service(ComFolderTree tree)
    {
        return new MailService(
            new DirectGateway(StandInSession.Create(Stores, standIn => standIn.Answering(nameof(IOutlookSession.ListFolders), _ => tree))),
            null, new StubIndexClient(Array.Empty<string>(), AliceMailbox.Frontier));
    }
}
