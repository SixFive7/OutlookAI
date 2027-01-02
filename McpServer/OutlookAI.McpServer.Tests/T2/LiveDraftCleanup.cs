// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The clean-up of a live test that makes a tagged draft: delete the draft by its EntryID, delete the run's other tagged
/// items, then prove that none is left. Everything goes through <see cref="LiveOutlookTestMailer"/>, whose guards decide
/// what may be deleted.
/// </summary>
internal static class LiveDraftCleanup
{
    /// <summary>
    /// Deletes <paramref name="entryId"/>, which must carry the tag and <paramref name="marker"/>, and the run's other
    /// tagged items in <paramref name="store"/>: the hub, or a business account the draft was made in. Tries three times,
    /// for an Outlook that is busy.
    /// </summary>
    internal static void DeleteDraft(string store, string marker, string entryId) => UpToThreeTimes(() =>
    {
        LiveOutlookTestMailer.DeleteItemByEntryId(store, entryId, marker);
        LiveOutlookTestMailer.DeleteTaggedArtifacts(store, marker);
    });

    /// <summary>The same for the one item alone, for a test that deletes the rest itself.</summary>
    internal static void DeleteItem(string store, string marker, string entryId) =>
        UpToThreeTimes(() => LiveOutlookTestMailer.DeleteItemByEntryId(store, entryId, marker));

    /// <summary>
    /// The end of a test that sent mail to the hub itself: deletes everything that carries <paramref name="marker"/>
    /// until nothing of it has come for a while, because a copy can still arrive in the Inbox or in Sent Items after one
    /// pass, and says how many went.
    /// </summary>
    internal static void DeleteUntilStableZero(string store, string marker, ITestOutputHelper output)
    {
        int deleted = 0;
        UpToThreeTimes(() => deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, marker));
        output.WriteLine($"cleanup: taggedArtifactsDeleted={deleted} (stable zero)");
    }

    private static void UpToThreeTimes(Action delete)
    {
        for (int attempt = 0; attempt < 3; attempt++)
        {
            try
            {
                delete();
                return;
            }
            catch (Exception) when (attempt < 2)
            {
                Thread.Sleep(1000);
            }
        }
    }

    /// <summary>
    /// Deletes the run's tagged items that appeared late, and asserts that none is left in <paramref name="store"/>: in
    /// the mailer's default folders, or in <paramref name="folderIds"/>.
    /// </summary>
    internal static void AssertNoTaggedArtifactsRemain(string store, string marker, ITestOutputHelper output, int[]? folderIds = null)
    {
        int remaining = LiveOutlookTestMailer.CountTaggedArtifactsAfterPurgingStragglers(
            store, marker, folderIds, out int stragglers);
        if (stragglers > 0)
        {
            output.WriteLine($"cleanup[{store}]: {stragglers} artifact(s) purged that Outlook showed only after the delete");
        }

        Assert.Equal(0, remaining);
    }
}
