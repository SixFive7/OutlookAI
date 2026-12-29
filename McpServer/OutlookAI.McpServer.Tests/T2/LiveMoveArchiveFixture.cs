using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state for the D39 move_mail/archive_mail live tier: the MailService under
/// test, an independent verify session, and one unique run marker (S3 double-match).
/// ALL move/archive writes target the test hub only (S2); the other four stores are
/// touched READ-ONLY (archive-folder resolution checks). Disposal purges this run's
/// tagged artifacts (Drafts/Inbox/Sent/Archive/Deleted) AND any leftover test folders.
///
/// Belt-and-braces (D39, user-mandated after the 7d incident): the constructor takes a
/// per-folder item-count SNAPSHOT of the ENTIRE hub store before any test write, and
/// <see cref="VerifyHubReconciled"/> re-walks the store after cleanup (each test's
/// post-cleanup assert AND fixture disposal) proving (a) zero items carrying this
/// run's marker anywhere in the store and (b) every folder's baseline-era item count
/// back at its pre-run value - so damage to REAL mail (which tag-based sweeps cannot
/// see) fails the run loudly. Writes are expected ONLY inside the hard folder
/// allowlist (Inbox, Sent Items, Drafts, Deleted Items as cleanup transit, the tagged
/// test folder, and the hub's designated Archive folder); a count change anywhere
/// else is reported as an allowlist escape. If the baseline snapshot cannot be taken,
/// the constructor throws and the whole collection is refused (D38 guard precedent).
/// </summary>
public sealed class LiveMoveArchiveFixture : IDisposable
{
    private readonly Lazy<OutlookComSession> _verifySession;
    private readonly Dictionary<string, int> _baselineCounts;
    private readonly DateTime _baselineUtc;

    /// <summary>First path segment of the hub's designated Archive folder; null while the hub has none.</summary>
    private string? _archiveFolderFirstSegment;

    public LiveMoveArchiveFixture()
    {
        Settings = LiveTestSettings.Load();

        // Fail-closed per-store count tripwire: no census, no live tier. Cheap after
        // the first fixture (one process-wide baseline).
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        RunMarker = LiveRunMarker.ForFixture("d39");
        _verifySession = new Lazy<OutlookComSession>(
            () => OutlookComSession.Connect(allowStartingOutlook: true),
            LazyThreadSafetyMode.ExecutionAndPublication);

        // Pre-clean leftover test folders from a crashed earlier run BEFORE the
        // baseline so their removal cannot skew the reconciliation (allowlist helper
        // only - never shell patterns, the 7d standing rule).
        LiveOutlookTestMailer.DeleteTestFolders(Settings.TestHubStoreDisplayName);

        // Baseline snapshot: per-folder mail-item counts across the WHOLE hub store.
        // A failure here throws out of the ctor and refuses the collection.
        _baselineCounts = CountByFolder(VerifySession.WalkStoreMailItems(Settings.TestHubStoreDisplayName));
        _baselineUtc = DateTime.UtcNow;

        // Resolved read-only, for allowlist classification in failure reports - and allowed to find
        // NOTHING (Q84). A PST hub, which is what every test guest has, has no Archive folder until
        // archive_mail makes one, and the read-only lookup no longer makes it; asking the old way
        // did, before this collection's first test ran. So "no designated Archive folder" is an
        // answer here, not a refusal, and the archiving tests decide what to expect from the
        // hub's state at THEIR start. Anything else still refuses the collection.
        ComArchiveFolderInfo? hubArchive = VerifySession.TryResolveArchiveFolder(Settings.TestHubStoreDisplayName, out string? archiveError);
        if (hubArchive == null && archiveError != ArchiveFolderResolution.NoDesignatedArchiveFolder)
        {
            throw new InvalidOperationException("Hub archive folder resolution failed - refusing the live tier: " + archiveError);
        }

        _archiveFolderFirstSegment = hubArchive?.StoreRelativePath.Split('\\')[0];
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>Per-run unique marker; every artifact subject carries tag + marker (S3).</summary>
    public string RunMarker { get; }

    /// <summary>Independent COM session for verification (and read-only resolution checks).</summary>
    public OutlookComSession VerifySession => _verifySession.Value;

    /// <summary>Builds a tagged subject: [OutlookAI-McpTest] + run marker + label.</summary>
    public string TaggedSubject(string label)
    {
        return LiveOutlookTestMailer.TaggedSubject(RunMarker, label);
    }

    /// <summary>This run's test folder name (carries the folder name prefix, D39).</summary>
    public string TestFolderName => LiveOutlookTestMailer.TestFolderNamePrefix;

    /// <summary>StoreID of a store by display name (via the verify session).</summary>
    public string GetStoreId(string storeDisplayName) => LiveIds.StoreIdOf(VerifySession, storeDisplayName);

    /// <summary>
    /// Post-cleanup reconciliation belt (call AFTER a test's own stable-zero sweep):
    /// re-walks the whole hub store and throws unless (a) zero items carry this run's
    /// marker anywhere and (b) every folder's baseline-era item count equals the
    /// pre-run snapshot. Late-materializing tagged copies (the documented sent-copy
    /// lag) get ONE extra stable-zero sweep before failing. Items that ARRIVED after
    /// the snapshot and carry no marker are reported as external arrivals, not
    /// failures. Returns a one-line report for test output.
    /// </summary>
    public string VerifyHubReconciled()
    {
        string hub = Settings.TestHubStoreDisplayName;
        IReadOnlyList<ComWalkedItem> walk = VerifySession.WalkStoreMailItems(hub);

        List<ComWalkedItem> strays = FindMarkerStrays(walk);
        if (strays.Count > 0)
        {
            // Benign race candidate: a tagged copy materialized after the test's
            // stable-zero window - sweep once more via the allowlisted helper, re-walk.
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

        // Counts moved - separate external arrivals (received after the snapshot,
        // unmarked) from real damage by re-counting baseline-era items only.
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
    /// A folder suite's clean-up in the hub (S3): each item it made, deleted by its EntryID - the mailer checks the
    /// tag and this run's marker - then the test folders, then the hub's sweep set, its Archive folder included,
    /// purged to a stable zero. A delete that fails is passed over: the sweep is the authority. The one copy of what
    /// four folder suites each restated (Q154).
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
                // The stable-zero sweep below is the authority.
            }
        }

        LiveOutlookTestMailer.DeleteTestFolders(hub);
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
            hub, RunMarker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
    }

    /// <summary>
    /// The hub's zero-artifact proof after a folder suite's test, its Sync Issues subtree included since soak fix 15 -
    /// a tagged artifact was once found stranded in Local Failures, where nothing had ever swept. Straggler-tolerant
    /// like the move/archive suites (batch A): the stable-zero sweep returns after its 10 s window, but under a
    /// full-suite load a seeded item can still materialize after it, and one purge pass is not enough either (a
    /// straggler can materialize between the purge and the count that follows it - measured), so it drives to a
    /// STABLE zero first and only then applies the straggler-tolerant count (S3-legal: tag AND this run's marker).
    /// <para>
    /// FOLDERS: what must be zero is LIVE test folders - anything still holding items, or still sitting outside
    /// Deleted Items. A test folder created and removed inside ONE Outlook session can wedge EMPTY in Deleted Items
    /// until Outlook restarts (Folders.Remove keeps failing with the synchronization error), which DeleteTestFolders
    /// documents, reports and tolerates; asserting the raw count pinned that Outlook limitation, not the contract.
    /// Then the store is re-walked against its baseline (<see cref="VerifyHubReconciled"/>). The one copy of what
    /// three folder suites each restated (Q154).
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
    /// <see cref="AssertHubClean"/> for a test that has swept the hub itself - deleting its test folders first,
    /// then the stable-zero sweep - and reconciles the store on its own terms: the straggler-tolerant count of this
    /// run's tagged artifacts and the count of live test folders, each of which must be zero. The move/archive
    /// suite and its stdio counterpart each wrote it out until the code-sharing refactor's S5a (T15).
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
            // Outside the teardown on purpose, exactly like LiveLifecycleFixture's copy: a
            // tripwire that can be swallowed is not one. Whether this is where the run gets
            // verified depends on the FILTER, which LiveTierRunPlan knows and this fixture
            // does not.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.MoveArchive);
        }
    }

    /// <summary>This fixture's own teardown, separated so the tripwire signal cannot be skipped.</summary>
    private void DisposeCore()
    {
        try
        {
            // Folders first (their tagged contents purge into Deleted Items), then
            // the item sweep - the same order the tests use.
            LiveOutlookTestMailer.DeleteTestFolders(Settings.TestHubStoreDisplayName);
        }
        catch (Exception)
        {
            // Best-effort final belt for folders.
        }

        try
        {
            LiveOutlookTestMailer.DeleteTaggedArtifacts(
                Settings.TestHubStoreDisplayName, RunMarker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        }
        catch (Exception)
        {
            // Best-effort - each test already cleaned up and asserted in finally.
        }

        try
        {
            // Final belt: the snapshot reconciliation must hold at collection end;
            // a violation throws and fails the run loudly (D39 task order).
            VerifyHubReconciled();
        }
        finally
        {
            if (_verifySession.IsValueCreated)
            {
                // Releases COM references only - Outlook keeps running (S7: never kill/close).
                _verifySession.Value.Dispose();
            }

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
    /// The hard write allowlist: hub Inbox, Sent Items, Drafts, Deleted Items
    /// (cleanup transit), the tagged test folder (any nesting), and the designated
    /// Archive folder. Used to CLASSIFY reconciliation failures - the count check
    /// itself covers every folder in the store.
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
    /// The hub's designated Archive folder's first segment, looked up again (read-only) while it
    /// is still unknown: a hub that had none when the collection started has one as soon as an
    /// archiving test ran archive_mail, and a failure report should classify writes into it as
    /// allowed. Null while the hub still has none.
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
