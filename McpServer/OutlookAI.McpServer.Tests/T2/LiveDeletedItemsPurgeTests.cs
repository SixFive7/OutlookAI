// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How an item is removed for good from Deleted Items in a cached Exchange mailbox, tried on two drafts of this run in the
/// test account. Delete() on the object that the move to Deleted Items gives back can return without an error and leave the
/// item there. So the purge takes it afresh from Deleted Items, by the EntryID it has there and its whole subject
/// (<see cref="LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems"/>).
/// <para>
/// For the first draft the test only writes down what Delete() on that object did. The second is purged, and then no row
/// with its subject may be left, and Deleted Items has to hold one item fewer.
/// </para>
/// <para>
/// Everything happens in the test account, the only store that the write guard allows, and only to items with the tag and
/// this run's marker in their subject. At the end, pass or fail, the sweep removes every item of this test by its marker,
/// and none may be left. The output has counts and whether two ids are the same, never an id.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveDeletedItemsPurgeTests
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDeletedItemsPurgeTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    public void AnItemOfThisRun_IsPurgedFromTheTestAccountsDeletedItems_ByThePurgeTheConfirmedLeftoverTakes()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = LiveRunMarker.ForFixture("q219");
        Exception? cleanupFailure = null;
        int left = -1;
        try
        {
            TryThePurge(hub, marker);
        }
        finally
        {
            try
            {
                int swept = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(hub, marker);
                left = LiveOutlookTestMailer.CountTaggedArtifacts(hub, marker);
                _output.WriteLine("cleanup by the sweep's path: " + swept.ToString(CultureInfo.InvariantCulture)
                    + " deletion(s), " + left.ToString(CultureInfo.InvariantCulture) + " item(s) of this test left");
            }
            catch (Exception ex) when (ex is InvalidOperationException or TimeoutException or System.Runtime.InteropServices.COMException)
            {
                cleanupFailure = ex;
                _output.WriteLine("cleanup by the sweep's path failed: " + ex.GetType().Name + ": " + ex.Message);
            }
        }

        Assert.True(cleanupFailure == null, "the cleanup of this test's items failed: " + cleanupFailure?.Message);
        Assert.True(left == 0, left.ToString(CultureInfo.InvariantCulture) + " item(s) of this test are left in the test account after its cleanup");
    }

    private void TryThePurge(string hub, string marker)
    {
        // Delete() on the object that the move gave back: written down, never asserted.
        string replaySubject = LiveOutlookTestMailer.TaggedSubject(marker, "purge trial, run 10 sequence");
        string replayId = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(hub, replaySubject, "q219 purge trial " + marker, Array.Empty<string>());
        DeletedItemsMove replay = LiveOutlookTestMailer.MoveTaggedItemToDeletedItems(hub, replayId, marker, deleteReturnedCopy: true);
        int replayRows = replay.EntryIdsInDeletedItems.Count;
        bool replaySameId = replayRows == 1 && SameId(replay.EntryIdsInDeletedItems[0], replay.MovedEntryId);
        _output.WriteLine("run 10's sequence in the test account: after Delete() on the moved copy, Deleted Items holds "
            + replayRows.ToString(CultureInfo.InvariantCulture) + " row(s) with its subject"
            + (replayRows == 0
                ? " - it purged here"
                : " - it did not purge here either; the row's id is the moved copy's: " + replaySameId.ToString(CultureInfo.InvariantCulture)));

        // The purge of an item taken afresh from Deleted Items.
        string subject = LiveOutlookTestMailer.TaggedSubject(marker, "purge trial");
        string id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(hub, subject, "q219 purge trial " + marker, Array.Empty<string>());
        DeletedItemsMove moved = LiveOutlookTestMailer.MoveTaggedItemToDeletedItems(hub, id, marker, deleteReturnedCopy: false);
        Assert.True(moved.EntryIdsInDeletedItems.Count == 1, "after the move, Deleted Items holds "
            + moved.EntryIdsInDeletedItems.Count.ToString(CultureInfo.InvariantCulture) + " row(s) with the item's subject, where it must hold one");
        string? idThere = moved.EntryIdsInDeletedItems[0];
        Assert.False(string.IsNullOrWhiteSpace(idThere), "the moved item's long-term EntryID could not be read in Deleted Items");
        _output.WriteLine("the moved item's id read afresh in Deleted Items is the moved copy's: "
            + SameId(idThere, moved.MovedEntryId).ToString(CultureInfo.InvariantCulture));

        ConfirmedLeftover pin = ConfirmedLeftover.Create("Q219's trial", ConfirmedLeftover.DeletedItemsFolderId, subject, ConfirmedLeftover.HashEntryId(idThere!));
        DeletedItemsPurge purge = LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems(hub, marker, pin);
        _output.WriteLine(purge.Describe(pin));

        Assert.True(purge.Present, "the purge did not find the moved item in Deleted Items by its EntryID and subject: " + purge.Describe(pin));
        Assert.True(purge.Purged, "the purge found the item and did not delete it: " + purge.Describe(pin));
        Assert.True(purge.Gone, "the purged item does not read back gone - a row with its subject is left, or Deleted Items did not lose exactly one item: "
            + purge.Describe(pin));
    }

    private static bool SameId(string? left, string? right)
    {
        return !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right)
            && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}
