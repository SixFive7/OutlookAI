// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the live tests of <c>move_mail</c>, <c>archive_mail</c> and folders share: the service under test, a COM
/// session of their own to check with, and one run marker. Everything is written in the test mailbox only; the other
/// stores are only read. When the fixture is disposed, this run's items and every leftover test folder are deleted.
/// <para>
/// Damage to real mail cannot be seen by looking for test items. So before the first write the constructor counts the
/// mails in every folder of the test mailbox, and <see cref="VerifyHubReconciled"/> reads the whole mailbox again after
/// the cleanup of a test and at the end. No item with this run's marker may be left anywhere, and every folder must
/// hold as many mails from before the run as it did. Tests write only in the Inbox, Sent Items, Drafts, Deleted Items,
/// the test folder and the Archive folder; a changed count in any other folder is named as such. When the first count
/// cannot be made, the constructor throws and none of these tests runs.
/// </para>
/// </summary>
public sealed class LiveMoveArchiveFixture : IDisposable
{
    private readonly ComGateway _outlook;
    private readonly Dictionary<string, int> _baselineCounts;
    private readonly DateTime _baselineUtc;

    /// <summary>The first part of the path of the test mailbox's Archive folder, or null while it has none.</summary>
    private string? _archiveFolderFirstSegment;

    public LiveMoveArchiveFixture()
    {
        Settings = LiveTestSettings.Load();

        // No count of every store, no live tests. Cheap after the first fixture: the process counts once.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        RunMarker = LiveRunMarker.ForFixture("d39");
        _outlook = new ComGateway();

        // A run that broke off can have left test folders. They go before the count, so that removing them later does
        // not change it. Only through this helper, which knows the test folders by their name.
        LiveOutlookTestMailer.DeleteTestFolders(Settings.TestHubStoreDisplayName);

        // The mails in every folder of the test mailbox. When this fails, the constructor throws and no test of the
        // collection runs.
        _baselineCounts = CountByFolder(VerifySession.WalkStoreMailItems(Settings.TestHubStoreDisplayName));
        _baselineUtc = DateTime.UtcNow;

        // Only looked up, never made, so that a failure can say whether a folder was one the tests may write to. A data
        // file has no Archive folder until archive_mail makes one, so "none" is an answer here; anything else refuses
        // the collection.
        ComArchiveFolderInfo? hubArchive = VerifySession.TryResolveArchiveFolder(Settings.TestHubStoreDisplayName, out string? archiveError);
        if (hubArchive == null && archiveError != ArchiveFolderResolution.NoDesignatedArchiveFolder)
        {
            throw new InvalidOperationException("Hub archive folder resolution failed - refusing the live tier: " + archiveError);
        }

        _archiveFolderFirstSegment = hubArchive?.StoreRelativePath.Split('\\')[0];
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>This run's marker. Every test item has the tag and this marker in its subject.</summary>
    public string RunMarker { get; }

    /// <summary>A COM session of the tests' own to check with and to look things up; connected again when Outlook went
    /// away.</summary>
    public OutlookComSession VerifySession => _outlook.GetOrConnect();

    /// <summary>A subject with the tag, this run's marker and a label.</summary>
    public string TaggedSubject(string label)
    {
        return LiveOutlookTestMailer.TaggedSubject(RunMarker, label);
    }

    /// <summary>The test folder's name. It is the same in every run, so each test first deletes one that an earlier run
    /// left.</summary>
    public string TestFolderName => LiveOutlookTestMailer.TestFolderNamePrefix;

    /// <summary>The StoreID of a store, by its display name.</summary>
    public string GetStoreId(string storeDisplayName) => LiveIds.StoreIdOf(VerifySession, storeDisplayName);

    /// <summary>
    /// Reads the whole test mailbox again and throws unless no item with this run's marker is left and every folder
    /// holds as many mails from before the run as it did. Call it after the test's own cleanup. Copies of a sent mail
    /// can show up late, so when it finds any it sweeps once more before it fails. Mails that came in during the run
    /// and have no marker are named in the returned line and are no failure.
    /// </summary>
    public string VerifyHubReconciled()
    {
        string hub = Settings.TestHubStoreDisplayName;
        IReadOnlyList<ComWalkedItem> walk = VerifySession.WalkStoreMailItems(hub);

        List<ComWalkedItem> strays = FindMarkerStrays(walk);
        if (strays.Count > 0)
        {
            // A copy that showed up after the test had swept: sweep once more and read again.
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                hub, RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
            walk = VerifySession.WalkStoreMailItems(hub);
            strays = FindMarkerStrays(walk);
        }

        if (strays.Count > 0)
        {
            IEnumerable<string> escaped = strays
                .Select(s => s.FolderPath + (IsAllowedWriteFolder(s.FolderPath) ? string.Empty : " [OUTSIDE WRITE ALLOWLIST]"))
                .Distinct(StringComparer.OrdinalIgnoreCase);
            throw new InvalidOperationException(
                $"Hub reconciliation FAILED: {strays.Count} item(s) carrying run marker {RunMarker} remain in: "
                + string.Join(", ", escaped));
        }

        Dictionary<string, int> post = CountByFolder(walk);
        if (CountsMatch(post, out _))
        {
            return $"hub reconciled: {_baselineCounts.Count} baseline folders, all item counts back at pre-run values";
        }

        // The counts changed. Count only the mails from before the run, so that a mail that came in meanwhile is not
        // taken for damage.
        Dictionary<string, int> refined = CountByFolder(
            walk.Where(i => i.ReceivedTime == null || i.ReceivedTime <= _baselineUtc));
        if (CountsMatch(refined, out _))
        {
            Dictionary<string, int> arrivals = new(StringComparer.OrdinalIgnoreCase);
            foreach (ComWalkedItem item in walk.Where(i => i.ReceivedTime != null && i.ReceivedTime > _baselineUtc))
            {
                arrivals[item.FolderPath] = arrivals.TryGetValue(item.FolderPath, out int n) ? n + 1 : 1;
            }

            return "hub reconciled: baseline-era counts match; external arrivals (not test writes): "
                + string.Join(", ", arrivals.Select(a => $"{a.Key}+{a.Value}"));
        }

        CountsMatch(refined, out List<string> damage);
        throw new InvalidOperationException(
            "Hub reconciliation FAILED - baseline-era item counts moved (pre -> post-cleanup): "
            + string.Join(", ", damage));
    }

    /// <summary>
    /// The cleanup after a folder test: each item it made, by its EntryID (the mailer checks the tag and this run's
    /// marker), then the test folders, then every folder of the sweep with the Archive folder, until nothing is found
    /// any more. A delete that fails is passed over, because the sweep after it decides.
    /// </summary>
    public void CleanUpHub(IEnumerable<string?> entryIds)
    {
        string hub = Settings.TestHubStoreDisplayName;
        foreach (string? entryId in entryIds.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (entryId == null)
            {
                continue;
            }

            try
            {
                LiveOutlookTestMailer.DeleteItemByEntryId(hub, entryId, RunMarker);
            }
            catch (Exception)
            {
                // The sweep below decides.
            }
        }

        LiveOutlookTestMailer.DeleteTestFolders(hub);
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
            hub, RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
    }

    /// <summary>
    /// Asserts after a folder test that none of this run's items is left in the test mailbox, the Sync Issues folders
    /// included, that no test folder is left, and that the mailbox holds what it held before
    /// (<see cref="VerifyHubReconciled"/>). It sweeps until nothing is found for a while and only then counts, because
    /// a mail can still show up after a sweep and even between the sweep and the count.
    /// <para>
    /// A test folder counts as left when it holds something or stands outside Deleted Items. An empty one in Deleted
    /// Items does not: Outlook can refuse to remove a folder that was made and removed in the same session until
    /// Outlook is restarted.
    /// </para>
    /// </summary>
    public void AssertHubClean(Action<string> output)
    {
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
            Settings.TestHubStoreDisplayName, RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        AssertNoTaggedArtifactOrLiveTestFolder(output);
        output(VerifyHubReconciled());
    }

    /// <summary>
    /// The part of <see cref="AssertHubClean"/> that counts: none of this run's items and no test folder is left. For a
    /// test that has swept the test mailbox itself and compares the folders itself.
    /// </summary>
    public void AssertNoTaggedArtifactOrLiveTestFolder(Action<string> output)
    {
        string hub = Settings.TestHubStoreDisplayName;
        int remaining = LiveOutlookTestMailer.CountTaggedArtifactsAfterPurgingStragglers(
            hub, RunMarker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive, out int stragglersPurged);
        if (stragglersPurged > 0)
        {
            output($"cleanup[{hub}]: {stragglersPurged} late-materialized artifact(s) purged (documented lag)");
        }

        Assert.Equal(0, remaining);

        TestFolderReading testFolders = LiveOutlookTestMailer.ReadTestFolders(hub);
        if (testFolders.EmptyInDeletedItems > 0)
        {
            output(
                $"cleanup[{hub}]: {testFolders.EmptyInDeletedItems} empty test folder(s) wedged in Deleted Items until Outlook restarts "
                + "(documented same-session limitation, no items involved)");
        }

        Assert.Equal(0, testFolders.Standing);
    }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the cleanup, so that no catch can swallow it. Whether this is the last collection of the run
            // depends on the filter: LiveTierRunPlan knows.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.MoveArchive);
        }
    }

    /// <summary>The cleanup itself, apart from <see cref="Dispose"/> so that the count of every store is made whatever
    /// happens here.</summary>
    private void DisposeCore()
    {
        try
        {
            // Folders first: what is in them goes to Deleted Items, which the sweep below covers.
            LiveOutlookTestMailer.DeleteTestFolders(Settings.TestHubStoreDisplayName);
        }
        catch (Exception)
        {
            // The sweep below goes on without it.
        }

        try
        {
            LiveOutlookTestMailer.DeleteTaggedArtifacts(
                Settings.TestHubStoreDisplayName, RunMarker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        }
        catch (Exception)
        {
            // Each test has already cleaned up and asserted it.
        }

        try
        {
            // The last look: a difference throws and fails the run.
            VerifyHubReconciled();
        }
        finally
        {
            // Releases COM references only. Outlook keeps running.
            _outlook.Dispose();

            Service.Dispose();
        }
    }

    private List<ComWalkedItem> FindMarkerStrays(IReadOnlyList<ComWalkedItem> walk)
    {
        return walk
            .Where(i => i.Subject != null && i.Subject.Contains(RunMarker, StringComparison.Ordinal))
            .ToList();
    }

    private bool CountsMatch(Dictionary<string, int> post, out List<string> deltas)
    {
        deltas = new List<string>();
        foreach (string folder in _baselineCounts.Keys.Union(post.Keys, StringComparer.OrdinalIgnoreCase))
        {
            int pre = _baselineCounts.TryGetValue(folder, out int p) ? p : 0;
            int now = post.TryGetValue(folder, out int n) ? n : 0;
            if (pre != now)
            {
                deltas.Add($"{folder}: {pre} -> {now}"
                    + (IsAllowedWriteFolder(folder) ? string.Empty : " [OUTSIDE WRITE ALLOWLIST]"));
            }
        }

        return deltas.Count == 0;
    }

    /// <summary>
    /// Whether the tests may write in this folder: the Inbox, Sent Items, Drafts, Deleted Items, the test folder and
    /// what is in it, and the Archive folder. It only says in a failure what kind of folder it was; the counts are
    /// compared for every folder.
    /// </summary>
    private bool IsAllowedWriteFolder(string folderPath)
    {
        if (folderPath.Contains(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal))
        {
            return true;
        }

        string first = folderPath.Split('\\')[0];
        return string.Equals(first, "Inbox", StringComparison.OrdinalIgnoreCase)
            || string.Equals(first, "Sent Items", StringComparison.OrdinalIgnoreCase)
            || string.Equals(first, "Drafts", StringComparison.OrdinalIgnoreCase)
            || string.Equals(first, "Deleted Items", StringComparison.OrdinalIgnoreCase)
            || string.Equals(first, ArchiveFolderFirstSegment(), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The first part of the Archive folder's path, looked up again while it is not known: a mailbox that had none when
    /// the collection started has one as soon as a test ran archive_mail. Null while it has none.
    /// </summary>
    private string? ArchiveFolderFirstSegment()
    {
        if (_archiveFolderFirstSegment == null)
        {
            ComArchiveFolderInfo? now = VerifySession.TryResolveArchiveFolder(Settings.TestHubStoreDisplayName, out _);
            _archiveFolderFirstSegment = now?.StoreRelativePath.Split('\\')[0];
        }

        return _archiveFolderFirstSegment;
    }

    private static Dictionary<string, int> CountByFolder(IEnumerable<ComWalkedItem> items)
    {
        Dictionary<string, int> counts = new(StringComparer.OrdinalIgnoreCase);
        foreach (ComWalkedItem item in items)
        {
            counts[item.FolderPath] = counts.TryGetValue(item.FolderPath, out int n) ? n + 1 : 1;
        }

        return counts;
    }
}

[CollectionDefinition(LiveCollections.MoveArchive)]
public sealed class LiveMoveArchiveCollection : ICollectionFixture<LiveMoveArchiveFixture>
{
}
