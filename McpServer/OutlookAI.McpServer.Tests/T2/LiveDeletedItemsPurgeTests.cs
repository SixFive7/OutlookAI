// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How an item is removed for good from Deleted Items in a cached Exchange mailbox, tried on a draft of this run in the test
/// account. Delete() on the object that the move to Deleted Items gives back can return without an error and leave the item
/// there. So the purge takes it afresh from Deleted Items, by the EntryID it has there and its whole subject
/// (<see cref="LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems"/>). Then no row with its subject may be left, and Deleted
/// Items has to hold one item fewer.
/// <para>
/// Everything happens in the test account, the only store that the write guard allows, and only to an item with the tag and
/// this run's marker in its subject. At the end, pass or fail, the sweep removes every item of this test by its marker, and
/// none may be left. The output has counts, never an id.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveDeletedItemsPurgeTests
{
    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDeletedItemsPurgeTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    public void AnItemOfThisRun_IsPurgedFromTheTestAccountsDeletedItems()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = LiveRunMarker.ForFixture("purge");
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
        string subject = LiveOutlookTestMailer.TaggedSubject(marker, "purge trial");
        string id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(hub, subject, "purge trial " + marker, Array.Empty<string>());
        IReadOnlyList<string?> idsThere = LiveOutlookTestMailer.MoveTaggedItemToDeletedItems(hub, id, marker);
        Assert.True(idsThere.Count == 1, "after the move, Deleted Items holds "
            + idsThere.Count.ToString(CultureInfo.InvariantCulture) + " row(s) with the item's subject, where it must hold one");
        string? idThere = idsThere[0];
        Assert.False(string.IsNullOrWhiteSpace(idThere), "the moved item's long-term EntryID could not be read in Deleted Items");

        PinnedItem pin = PinnedItem.Create("The purge trial", PinnedItem.DeletedItemsFolderId, subject, PinnedItem.HashEntryId(idThere!));
        DeletedItemsPurge purge = LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems(hub, marker, pin);
        _output.WriteLine(purge.Describe(pin));

        Assert.True(purge.Present, "the purge did not find the moved item in Deleted Items by its EntryID and subject: " + purge.Describe(pin));
        Assert.True(purge.Purged, "the purge found the item and did not delete it: " + purge.Describe(pin));
        Assert.True(purge.Gone, "the purged item does not read back gone - a row with its subject is left, or Deleted Items did not lose exactly one item: "
            + purge.Describe(pin));
    }
}
