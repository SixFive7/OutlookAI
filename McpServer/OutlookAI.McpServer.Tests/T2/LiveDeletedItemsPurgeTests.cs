// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2, cached Exchange: the purge the bystander's confirmed leftover takes from Deleted Items (Q219 (a)), tried on items
/// of this run in the test account before it ever runs on the bystander - and run 10's sequence beside it.
/// <para>
/// <b>Why.</b> On 2026-11-18 run 10 moved the confirmed leftover from the bystander's Sent Items to its Deleted Items
/// and called Delete() on the copy the move handed back: that returned without error and did not purge it
/// (Docs/live-tier-on-the-vm.md section 4.4a). The maintainer's answer to Q219 was to purge it from Deleted Items,
/// by its new EntryID, with the path tried on a test item in the test account first. This is that trial, and it stays
/// in the Exchange VM's write run, so the purge is proven again on every one.
/// </para>
/// <para>
/// <b>What it does, all in the test account and all to items of this run</b> - each subject carries the tag and this
/// run's marker, and the write guard grants the test account alone: two drafts are saved. The first is moved to
/// Deleted Items and Delete() is called on the copy the move handed back, as in run 10; the test reports whether that
/// left a row there, and never fails on it. The second is moved there and purged by
/// <see cref="LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems"/> - the purge
/// <see cref="LiveOutlookTestMailer.RemoveConfirmedLeftover"/> runs, pinned the same way, by the long-term EntryID read
/// afresh from Deleted Items AND the exact subject - and must read back gone: no row left with its subject, and
/// Deleted Items one item lighter. At the end, pass or fail, the sweep's own path takes back every item of this test by
/// its marker - which purges from Deleted Items with items it takes from the folder itself - and none may be left: a
/// third reading of the same question, and the test's own cleanup, whatever filter the run has.
/// </para>
/// <para>
/// Content-free (S4): counts and yes-or-no comparisons of ids, never an id or another item's subject.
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
        // Run 10's sequence: moved to Deleted Items, then Delete() on the copy the move handed back. Reported, never failed.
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

        // The purge: moved to Deleted Items, then purged by the path the confirmed leftover takes.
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
