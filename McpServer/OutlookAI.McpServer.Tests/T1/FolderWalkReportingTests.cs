// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The store list and the folder walk are not allowed to lose things quietly - gaps G2 and
/// G3 of <c>Docs/completeness-gaps.md</c>, which are one subject: everything in this
/// server is keyed by a store DISPLAY NAME and bounded by one folder walk, so a store that
/// cannot be named and a walk that stopped early both went missing without a field to say so.
/// <para>
/// WHAT THE TWO LOOKED LIKE BEFORE. <b>G2</b>: a store whose <c>DisplayName</c> read threw
/// was dropped from <c>list_folders</c> outright - its whole folder tree simply absent.
/// <b>G3</b>: the folder walks stopped
/// at the 10 000-folder walk cap and at depth 64 with no flag, and <c>FoldersOutcome.Truncated</c>
/// was computed as "is this page short of the LIST" - a list the walk had already truncated -
/// so the only truncation it could not see was the one that lost folders rather than deferring
/// them. A search meets the same two through the count of its mails (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// <para>
/// Everything below drives the REAL <see cref="MailService"/> - its paging and its advice -
/// through a stand-in Outlook session. No mailbox and no Windows Search index are touched. The one half
/// that cannot be reached from here is the COM read that FAILS in the first place: producing
/// a store whose <c>DisplayName</c> throws, a profile of 10 000 folders or a cyclic folder
/// tree needs a live profile. So the COM layer's job is to hand up the label and the bounds,
/// and these tests own everything after that - which is where the whole defect lived, since
/// the drops were all decisions taken above the COM call.
/// </para>
/// </summary>
public sealed class FolderWalkReportingTests
{
    private const string DelegateStore = "Shared Mailbox";
    private const string NamedStore = "Store A";

    /// <summary>The label the COM layer gives the second store of a profile when it will not name it.</summary>
    private static readonly string Unnamed = StoreNaming.LabelForUnnamedStore(2);

    // ============================================================ G2: naming the unnameable

    [Fact]
    public void AnUnnameableStore_IsListed_UnderALabelThatSaysWhatItIs()
    {
        // The defect: this store's entire folder tree was absent from list_folders, and the
        // payload said nothing at all - not a count, not a flag. It is listed now, and the
        // label travels with the one fact that keeps it honest.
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
        // Putting the label in the payload creates exactly one wrong turn - an agent reads it as a
        // store name and passes it back. Since Q133 a store is addressed by its storeId, which a
        // store without a name has like any other, so the answer that prints the label says the
        // label is only for reading and the storeId is what to pass.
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
        // Gaps G1 and G2 were about names: a typo answered as an empty tree, and a store that would
        // not say its name could be neither matched nor ruled out. Stores are addressed by ID now
        // (Q133), so an unknown ID is simply refused - and the unnamed store is listed with its own ID.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }));

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.ListFolders(TestFolders.StoreId("typo")));

        Assert.Contains("No store in this Outlook profile has the ID", refused.Message, StringComparison.Ordinal);
        Assert.Contains("'" + NamedStore + "' (" + TestFolders.StoreId(NamedStore) + ")", refused.Message, StringComparison.Ordinal);
        Assert.Contains("(" + TestFolders.StoreId(Unnamed) + ")", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreScopedListing_AddressesAStoreWithoutAName_ByItsId()
    {
        // A scope by NAME had to leave such a store out - its name could not be read to match. Its ID can.
        using MailService service = Service(Tree(new[] { Folder(Unnamed, "Inbox") }, storesUnnamed: 1));

        FoldersOutcome outcome = service.ListFolders(TestFolders.StoreId(Unnamed));

        StoreFoldersView store = Assert.Single(outcome.Stores);
        Assert.True(store.NameUnreadable);
        Assert.Contains(outcome.Advice!, a => a.Contains("storeId addresses it", StringComparison.Ordinal));
    }

    [Fact]
    public void TheLabel_IsStablePerProfilePosition_AndRecognisable()
    {
        Assert.Equal("(unnamed store 1)", StoreNaming.LabelForUnnamedStore(1));
        Assert.Equal("(unnamed store 17)", StoreNaming.LabelForUnnamedStore(17));
        Assert.True(StoreNaming.IsUnnamedStoreLabel(StoreNaming.LabelForUnnamedStore(3)));
        Assert.False(StoreNaming.IsUnnamedStoreLabel("Outlook Data File"));
        Assert.False(StoreNaming.IsUnnamedStoreLabel(null));

        // 1-based, because Namespace.Stores is - an off-by-one here would label two different
        // stores the same on two different code paths.
        Assert.Throws<ArgumentOutOfRangeException>(() => StoreNaming.LabelForUnnamedStore(0));
    }

    // ====================================================== G3: a walk that stopped early

    [Fact]
    public void AWalkStoppedByItsCap_ReportsTruncated_WhereItUsedToReportComplete()
    {
        // THE DEFECT, exactly: the tree is short, the page is not, and `truncated` was
        // computed against the already-truncated list - so it answered false and the listing
        // read as the whole profile.
        using MailService service = Service(Tree(new[] { Folder(NamedStore, "Inbox") }, walkCapReached: true));

        FoldersOutcome outcome = service.ListFolders();

        Assert.True(outcome.Truncated);
        Assert.True(outcome.WalkCapReached);
        Assert.Null(outcome.FoldersNotRead);
    }

    [Fact]
    public void AWalkStoppedByItsCap_OffersNoContinuation_BecauseNoneExists()
    {
        // nextOffset would be an instruction that cannot work: the next call re-walks the
        // same tree and stops in the same place. The remedy is a narrower walk, and it is in
        // the advice rather than in a field that promises paging.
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
        // The other half of every flag: a listing that lost nothing must stay silent, or the
        // flag becomes wallpaper before the day it matters.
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
        // The two causes are independent: folders past this page are reachable by offset,
        // folders past the cap are not, and an answer can be short of both at once.
        List<ComFolderInfo> many = new List<ComFolderInfo>();
        for (int i = 0; i < MailService.FoldersPerCallCap + 3; i++)
        {
            many.Add(Folder(NamedStore, "F" + i.ToString("D5", CultureInfo.InvariantCulture)));
        }

        FoldersOutcome outcome = MailService.PageFolders(new ComFolderTree(many, walkCapReached: true), offset: 0);

        Assert.True(outcome.Truncated);
        Assert.Equal(MailService.FoldersPerCallCap, outcome.NextOffset);
        Assert.True(outcome.WalkCapReached);
    }

    [Fact]
    public void TheListingAdvice_IsPureAndSaysOneThingPerHole()
    {
        Assert.Null(MailService.DescribeFolderListingCoverage(false, 0, 0));

        IReadOnlyList<string> all = MailService.DescribeFolderListingCoverage(true, 1, 2)!;
        Assert.Equal(3, all.Count);
    }

    // ================================================ a shared mailbox's folder, matched by its name

    [Fact]
    public void ANameListFromACutWalk_IsMarked_SoThatNoQueryIsBoundByIt()
    {
        // The index files a shared mailbox's folders flat, by name. A name the walk never reached is a folder the query
        // would leave out, so the mark keeps the query from being bound by the list (gap G4); the list itself is the same.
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
        // Microsoft documents NO ordering for Folder.Folders, so the order list_folders pages by exists
        // only because this comparator imposes it.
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

        // The tiebreak: two siblings may share a name, and without a second key the pair could swap
        // between two pages of the listing, so one is shown twice and the other never.
        Assert.True(OutlookComSession.CompareSiblings(("Archive", 2), ("Archive", 3)) < 0);
        Assert.True(OutlookComSession.CompareSiblings(("Archive", 3), ("archive", 2)) > 0);
        Assert.Equal(0, OutlookComSession.CompareSiblings(("Archive", 3), ("archive", 3)));
    }

    // ================================================================== fixtures

    private static ComFolderInfo Folder(string store, string path)
    {
        return new ComFolderInfo(store, path, path, 1, 0);
    }

    private static ComFolderTree Tree(
        IReadOnlyList<ComFolderInfo> folders,
        bool walkCapReached = false,
        int storesUnnamed = 0)
    {
        return new ComFolderTree(folders, walkCapReached, storesUnnamed);
    }

    private static MailService Service(ComFolderTree tree)
    {
        ComStoreDetail[] stores =
        {
            new ComStoreDetail(NamedStore, "store-a", 0, true),
            new ComStoreDetail(Unnamed, "store-unnamed", 3, null, nameUnreadable: true),
            new ComStoreDetail(DelegateStore, "store-delegate", 1, true),
        };
        return new MailService(
            new DirectGateway(StandInSession.Create(stores, standIn => standIn.Answering(nameof(IOutlookSession.ListFolders), _ => tree))),
            null, new StubIndexClient(Array.Empty<string>(), AliceMailbox.Frontier));
    }
}
