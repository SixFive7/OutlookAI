// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the corpus tool concludes from a store, over a made-up one. What it could not read it names, and then it calls nothing
/// clean, writes no manifest and removes no folder. And the store and the folder it was told of are the ones it writes to, or it
/// stops.
/// </summary>
public sealed class CorpusStoreReadingTests : IDisposable
{
    private const string CorpusId = "vm1";
    private const int OutboxId = 4;
    private const int InboxId = 6;
    private const int DeletedItemsId = 3;
    private static readonly DateTime Anchor = new(2026, 8, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly CorpusPlan Plan = new(new CorpusPlanOptions(CorpusId, 4242, Anchor));
    private static readonly string Created = CorpusManifest.CreatedFolderPrefix + "one";

    private readonly StandInStore _store = new("corpus") { ExchangeStoreType = StoreTypes.NotExchange };
    private readonly TempFolder _disk = new();

    /// <summary>A data file that says it has an Inbox and Deleted Items, and no other default folder.</summary>
    public CorpusStoreReadingTests() => TheStoreSaysItHas(SpecialFolders.FolderIpmInboxValid | SpecialFolders.FolderIpmWastebasketValid);

    public void Dispose() => _disk.Dispose();

    private void TheStoreSaysItHas(int folders) => _store.PropertyAccessor.All[SpecialFolders.ValidFolderMaskSchema] = folders;

    /// <summary>The store says that it has an Outbox, and does not open it.</summary>
    private void TheOutboxDoesNotOpen() => TheStoreSaysItHas(
        SpecialFolders.FolderIpmInboxValid | SpecialFolders.FolderIpmWastebasketValid | SpecialFolders.FolderIpmOutboxValid);

    private static CorpusManifest Manifest(params StandInFolder[] created)
    {
        CorpusManifest manifest = CorpusManifest.Create(new CorpusManifestHeader(
            CorpusManifest.CurrentVersion, CorpusId, 4242, CorpusManifest.FormatUtc(Anchor), Plan.Options.ShapeKey, "corpus", null, "PropertyAccessor", "InPlaceWithSentFlag"));
        foreach (StandInFolder folder in created)
        {
            manifest.Add(new CorpusManifestFolder(folder.EntryID, folder.Name, InboxId));
        }

        return manifest;
    }

    /// <summary>Runs one step of the tool, with the checkpoint that only its runner makes.</summary>
    private static T InTheTool<T>(Func<ComStaCheckpoint, T> step) =>
        ComStaRunner.Run("a test", new ComStaBudget(TimeSpan.FromSeconds(60), TimeSpan.FromSeconds(60), TimeSpan.FromSeconds(10)), checkpoint =>
        {
            checkpoint.OutlookBound("Test Profile");
            return step(checkpoint);
        });

    private ComCorpusMailbox.ScanResult Scan(CorpusManifest? manifest = null) =>
        InTheTool(checkpoint => ComCorpusMailbox.ScanStore(_store, manifest, CorpusId, checkpoint));

    // ------------------------------------------------------------------ what was not read

    [Fact]
    public void AStoreThatReadsWhole_HasNothingUnread()
    {
        StandInItem item = _store.Inbox.Put(Plan.BuildSubject(1), "IPM.Note");
        _store.Inbox.Put("Lunch", "IPM.Note");

        ComCorpusMailbox.ScanResult scan = Scan();

        Assert.Equal(new[] { new ComCorpusMailbox.ScanRow(1, item.EntryID, InboxId) }, scan.Items);
        Assert.Empty(scan.Unread);
    }

    [Fact]
    public void EachFolderThatDidNotRead_IsNamed_AndTheRestIsStillRead()
    {
        _store.Inbox.Put(Plan.BuildSubject(1), "IPM.Note");
        StandInFolder recorded = _store.Root.Add(Created, 0);
        CorpusManifest manifest = Manifest(recorded);
        TheOutboxDoesNotOpen();
        _store.DeletedItems.TableFailures = 1;
        _store.Inbox.FoldersFail = true;
        recorded.TableFailures = 1;

        ComCorpusMailbox.ScanResult scan = Scan(manifest);

        Assert.Single(scan.Items);
        Assert.Contains(scan.Unread, line => line.StartsWith(CorpusPlan.DefaultFolderLabel(OutboxId), StringComparison.Ordinal));
        Assert.Contains(scan.Unread, line => line.StartsWith(CorpusPlan.DefaultFolderLabel(DeletedItemsId), StringComparison.Ordinal));
        Assert.Contains(scan.Unread, line => line.Contains("below " + CorpusPlan.DefaultFolderLabel(InboxId), StringComparison.Ordinal));
        Assert.Equal(4, scan.Unread.Count);
    }

    [Fact]
    public void ARecordedFolderThatIsGone_IsNotUnread_AndOneThatDoesNotOpenIs()
    {
        StandInFolder recorded = _store.Root.Add(Created, 0);
        CorpusManifest manifest = Manifest(recorded);
        _store.Root.Folders.All.Remove(recorded);
        Assert.Empty(Scan(manifest).Unread);

        _store.Session.Breaks = true;
        Assert.Contains(Scan(manifest).Unread, line => line.Contains("'" + Created + "'", StringComparison.Ordinal));
    }

    [Fact]
    public void ARecoveredManifest_IsWrittenOnlyWhenTheStoreWasReadWhole_AndTheOldOneIsWholeUntilThen()
    {
        string path = Path.Combine(_disk, "manifest.jsonl");
        File.WriteAllText(path, "the old one");
        _store.Inbox.Put(Plan.BuildSubject(1), "IPM.Note");

        TheOutboxDoesNotOpen();
        Assert.False(CorpusCommands.WriteReindexed(path, Manifest().Header, Scan()));
        Assert.Equal("the old one", File.ReadAllText(path));

        TheStoreSaysItHas(SpecialFolders.FolderIpmInboxValid | SpecialFolders.FolderIpmWastebasketValid);
        Assert.True(CorpusCommands.WriteReindexed(path, Manifest().Header, Scan()));
        Assert.Single(CorpusManifest.Parse(File.ReadAllLines(path)).Items);
        Assert.Equal(new[] { path }, Directory.GetFiles(_disk));
    }

    // ------------------------------------------------------------------ what a probe left in another store

    private ComCorpusMailbox.ResidueSweep SweepResidue() => InTheTool(
        checkpoint => ComCorpusMailbox.SweepProbeResidue(_store.Session, _store, _store.DisplayName, _store.StoreID, CorpusId, checkpoint));

    [Fact]
    public void AProbeItemThatIsDeleted_LeavesNothing_AndWhatIsNoProbeItemStays()
    {
        StandInItem probe = _store.DeletedItems.Put(Plan.BuildSubject(CorpusPlan.ProbeOrdinal), "IPM.Note");
        StandInItem corpus = _store.DeletedItems.Put(Plan.BuildSubject(1), "IPM.Note");

        ComCorpusMailbox.ResidueSweep swept = SweepResidue();

        Assert.Equal((1, 0, true), (swept.Found, swept.Left, swept.Clean));
        Assert.Null(probe.Folder);
        Assert.Same(_store.DeletedItems, corpus.Folder);
    }

    [Fact]
    public void AProbeItemThatDoesNotGo_IsSaidToBeThere()
    {
        _store.DeletedItems.Put(Plan.BuildSubject(CorpusPlan.ProbeOrdinal), "IPM.Note").DeleteFails = true;

        ComCorpusMailbox.ResidueSweep swept = SweepResidue();

        Assert.Equal((1, 1, false), (swept.Found, swept.Left, swept.Clean));
    }

    [Fact]
    public void AStoreThatDidNotRead_IsNotClean()
    {
        _store.DeletedItems.TableFailures = 1;

        Assert.False(SweepResidue().Clean);
    }

    // ------------------------------------------------------------------ the folders a teardown removes

    private (int Moved, List<string> Kept) RemoveFolders(CorpusManifest manifest)
    {
        List<string> kept = new();
        return (InTheTool(checkpoint => ComCorpusMailbox.RemoveCreatedFolders(_store.Session, _store.StoreID, manifest, checkpoint, kept)), kept);
    }

    [Fact]
    public void AnEmptyCreatedFolder_IsRemoved_WithTheCreatedFolderInIt()
    {
        StandInFolder outer = _store.Root.Add(Created, 0);
        StandInFolder inner = outer.Add(CorpusManifest.CreatedFolderPrefix + "two", 0);

        (int moved, List<string> kept) = RemoveFolders(Manifest(outer, inner));

        Assert.Equal(2, moved);
        Assert.Empty(kept);
        Assert.Same(_store.DeletedItems, outer.Parent);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ACreatedFolderThatHoldsSomethingElse_Stays_AndIsNamed(bool aFolder)
    {
        StandInFolder folder = _store.Root.Add(Created, 0);
        if (aFolder)
        {
            folder.Add("Projects", 0);
        }
        else
        {
            folder.Put("Lunch", "IPM.Note");
        }

        (int moved, List<string> kept) = RemoveFolders(Manifest(folder));

        Assert.Equal(0, moved);
        Assert.Contains("'" + Created + "'", Assert.Single(kept), StringComparison.Ordinal);
        Assert.Same(_store.Root, folder.Parent);
    }

    // ------------------------------------------------------------------ the store and the folder that are meant

    private static StandInList<StandInStore> Profile(params StandInStore?[] stores) => new(stores.ToList()!);

    [Fact]
    public void AStoreIsFoundByItsName_OnlyWhenThatNameIsOneStores()
    {
        StandInStore other = new("bystander");
        Assert.Same(_store, ComCorpusMailbox.FindStore(Profile(other, _store), "corpus"));
        Assert.Null(ComCorpusMailbox.FindStore(Profile(other), "corpus"));

        // The one that was looked at could be another than the one that is written.
        Assert.Contains("Two stores", Assert.Throws<InvalidOperationException>(() => ComCorpusMailbox.FindStore(Profile(_store, new StandInStore("CORPUS")), "corpus")).Message, StringComparison.Ordinal);
        Assert.Throws<InvalidOperationException>(() => ComCorpusMailbox.FindStore(Profile(null, _store), "corpus"));
        Assert.Throws<InvalidOperationException>(() => ComCorpusMailbox.FindStore(Profile(_store, null), "corpus"));
    }

    [Fact]
    public void ARecordedFolderUnderAnotherName_IsNotBuiltIn_AndWhatItHoldsIsMisplaced()
    {
        StandInFolder folder = _store.Root.Add(Created, 0);
        StandInItem item = folder.Put(Plan.BuildSubject(1), "IPM.Note");
        CorpusManifest manifest = Manifest(folder);
        CorpusManifestFolder recorded = manifest.Folders.Single();
        Assert.Same(folder, ComCorpusMailbox.OpenToBuildIn(_store, recorded));

        folder.Name = "Projects";

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => ComCorpusMailbox.OpenToBuildIn(_store, recorded));
        Assert.Contains(Created, refused.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { new ComCorpusMailbox.ScanRow(1, item.EntryID, 0) }, Scan(manifest).Items);

        _store.Root.Folders.All.Remove(folder);
        Assert.Null(ComCorpusMailbox.OpenToBuildIn(_store, recorded));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnItemThatWasSavedInAnotherStore_StopsTheBuild_AndTheMessageSaysWhatBecameOfIt(bool deleteFails)
    {
        StandInItem item = _store.Inbox.Put(Plan.BuildSubject(1), "IPM.Note");
        item.DeleteFails = deleteFails;
        string id = item.EntryID;

        ComCorpusMailbox.RequireSavedInTarget(_store.Session, id, _store.StoreID, _store.StoreID, 1, CorpusId);
        InvalidOperationException stopped = Assert.Throws<InvalidOperationException>(
            () => ComCorpusMailbox.RequireSavedInTarget(_store.Session, id, _store.StoreID, "store of the target", 1, CorpusId));

        Assert.Same(deleteFails ? _store.Inbox : _store.DeletedItems, item.Folder);
        Assert.Contains(deleteFails ? "STILL THERE" : "It was deleted there", stopped.Message, StringComparison.Ordinal);
        Assert.Contains(_store.StoreID, stopped.Message, StringComparison.Ordinal);
        Assert.Contains(id, stopped.Message, StringComparison.Ordinal);
    }
}
