// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live half of the sweep of test items: what <see cref="ArtifactSweepPolicy"/> counts and purges with.
/// <para>
/// Test folders go first, deepest first, and only when every item in them carries the tag
/// (<see cref="LiveOutlookTestMailer.DeleteTestFolders"/>): their items land in Deleted Items, which the sweep of the items
/// empties of them.
/// </para>
/// <para>
/// On the Exchange VM's test account, which is a real mailbox, three things are added:
/// </para>
/// <list type="bullet">
/// <item><b>The purge takes only items of a recorded run</b>: those with the tag and this run's marker, then those with the
/// tag and the marker of an earlier run that the host recorded and handed in (<see cref="LiveRunMarker.Prior"/>). So the
/// leftovers of a run that broke off are taken back by the next one, by marker and never by a pattern of subjects. An item
/// is found by its subject, deleted by its EntryID, and only when its subject carries both texts. Deleted Items is swept
/// last, so that a deleted test item goes from there too.</item>
/// <item><b>Then the mailbox as the server holds it</b> (<see cref="SweepThroughMapi"/>), by the same rule: Outlook shows
/// that machine's own copy, which can miss what the server holds.</item>
/// <item><b>Before the run the hub is read</b>, the copy and the server's (<see cref="CheckHubBeforeTheRun"/>). Leftovers of
/// recorded runs are reported and left for this run's sweep. A tagged item without a recorded marker refuses the run:
/// nothing will delete it, so the run could never end clean.</item>
/// </list>
/// </summary>
public static class LiveArtifactSweep
{
    /// <summary>
    /// What a count looks for: the live-tier tag without its brackets, because the search filter matches plain text.
    /// <c>T1/CorpusTagSeparationTests</c> holds that the tag of the measurement corpus stays apart from it.
    /// </summary>
    public const string TagText = LiveOutlookTestMailer.TagText;

    /// <summary>True on the machine whose hub is a real Exchange account: the Exchange VM's test account.</summary>
    public static bool SweepsByRecordedMarkers(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount;
    }

    /// <summary>
    /// The folders that are counted and swept: on the Exchange VM's test account the hub's folders with its archive, which
    /// is small there and which archive_mail writes to; elsewhere the mailer's default folders.
    /// </summary>
    public static int[]? FoldersFor(LiveTestSettings settings)
    {
        return SweepsByRecordedMarkers(settings) ? LiveOutlookTestMailer.HubSweepFolderIdsWithArchive : null;
    }

    /// <summary>
    /// The proof after a run: no item with the test tag, of this run or an earlier one, remains in any store's Drafts,
    /// Inbox, Sent Items, Outbox, Deleted Items, Junk Email, the Sync Issues folders, contacts or calendars. LiveDraftTests,
    /// LiveSendTests and the run's last collection run it. It reports counts, never a subject.
    /// <para>
    /// The copies of a mail sent to itself can arrive after the test that sent it has cleaned up, most of all while a
    /// mailbox synchronizes. So they are purged here first, by their tag, and the count has to stay at zero after that.
    /// </para>
    /// <para>
    /// Which stores are visited and which may be purged is <see cref="ArtifactSweepPolicy"/>'s decision. A store nothing may
    /// write to is only counted, and may keep the tagged items it held before the run (<see cref="LiveArtifactBaseline"/>).
    /// </para>
    /// <para>
    /// Then every item that this process recorded by its EntryID (<see cref="LiveArtifactLedger"/>) is looked up, and
    /// removed when it still opens (<see cref="SweepLedger"/>): after a crash of Outlook a tagged item can open by its
    /// EntryID while no folder's table lists it. Every refusal is thrown together, after all parts have run.
    /// </para>
    /// </summary>
    /// <param name="settings">The run's settings.</param>
    /// <param name="output">Where every line goes.</param>
    /// <param name="stage">
    /// When the ledger's part runs, for its lines: <see cref="LedgerSweepTally.AfterTheFolders"/> unless the end of the run
    /// says otherwise.
    /// </param>
    public static void ProveNoTaggedArtifactRemains(LiveTestSettings settings, Action<string> output, string stage = LedgerSweepTally.AfterTheFolders)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(output);
        List<string> refusals = new();
        Collect(refusals, () => refusals.AddRange(ArtifactSweepPolicy.SweepTestFolders(
            ArtifactSweepPolicy.Assess(settings), LiveOutlookTestMailer.ReadTestFolders, store => LiveOutlookTestMailer.DeleteTestFolders(store), output)));
        Collect(refusals, () => ArtifactSweepPolicy.Run(
            settings,
            store => CountTagged(settings, store),
            store => PurgeUntilStableZero(settings, store),
            output,
            LiveArtifactBaseline.Current));
        refusals.AddRange(SweepLedger(settings, stage, output));
        if (SweepsByRecordedMarkers(settings))
        {
            Collect(refusals, () =>
            {
                string? refusal = SweepThroughMapi(
                    settings.TestHubStoreDisplayName, onServer: true, LiveRunMarker.Current, LiveRunMarker.Prior, TimeSpan.FromMinutes(1), output);
                if (refusal != null)
                {
                    output(refusal);
                    refusals.Add(refusal);
                }
            });
        }

        if (refusals.Count > 0)
        {
            throw new InvalidOperationException(string.Join(Environment.NewLine, refusals));
        }
    }

    /// <summary>
    /// Sweeps the hub's mailbox as the server holds it, on the Exchange VM (<see cref="ServerCopySweep"/>). The server gets
    /// <paramref name="catchUp"/> to follow what the run has just deleted in Outlook; then what a recorded run left there is
    /// deleted. Returns the refusal, or null. A test guest has no server and tries the same deletes on its mail file
    /// (<see cref="LiveServerCopySweepTests"/>).
    /// </summary>
    internal static string? SweepThroughMapi(
        string hub, bool onServer, string current, IReadOnlyList<string> prior, TimeSpan catchUp, Action<string> output)
    {
        LiveStoreWriteGuard.Assert(hub, StoreWriteKind.Delete, nameof(SweepThroughMapi));
        LiveStoreWriteGuard.Assert(hub, StoreWriteKind.Folder, nameof(SweepThroughMapi));
        (string profile, byte[] storeId) = LiveOutlookTestMailer.ReadStoreAddress(hub);
        Stopwatch waited = Stopwatch.StartNew();
        return MapiMailbox.Use(profile, storeId, onServer, forWriting: true, mailbox => ServerCopySweep.Run(
            hub,
            mailbox,
            current,
            prior,
            () =>
            {
                if (waited.Elapsed >= catchUp)
                {
                    return false;
                }

                Thread.Sleep(TimeSpan.FromSeconds(5));
                return true;
            },
            output));
    }

    /// <summary>The words a line starts with when an OUTLOOK.EXE ended unexpectedly. The guest runner reads them.</summary>
    public const string OutlookEndedUnexpectedly = "OUTLOOK ENDED UNEXPECTEDLY";

    /// <summary>
    /// The words a line starts with when Outlook could not be restarted for the second sweep. The guest runner fails the run
    /// on them.
    /// </summary>
    public const string OutlookNotRestarted = "OUTLOOK NOT RESTARTED";

    /// <summary>
    /// Looks up the items the ledger recorded, by their EntryIDs, in each store the plan may delete from, and removes the
    /// ones that still open (<see cref="LiveOutlookTestMailer.SweepLedgerEntries"/>); one line per store. A store that no
    /// test may delete from is never opened: the write guard stands before every record of a write, so it should hold none,
    /// and a line counts any it does. Items recorded in a store that the plan does not visit are a refusal, because nothing
    /// would look them up. Returns the refusals and throws nothing of its own.
    /// </summary>
    public static IReadOnlyList<string> SweepLedger(LiveTestSettings settings, string stage, Action<string> output)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentException.ThrowIfNullOrWhiteSpace(stage);
        ArgumentNullException.ThrowIfNull(output);
        ArtifactLedger ledger = LiveArtifactLedger.Current;
        IReadOnlyList<LedgerEntry> all = ledger.Snapshot();
        output("ledger " + stage + ": " + all.Count.ToString(CultureInfo.InvariantCulture) + " item(s) of this run recorded by EntryID in "
            + all.Select(e => e.Store).Distinct(StringComparer.OrdinalIgnoreCase).Count().ToString(CultureInfo.InvariantCulture) + " store(s); "
            + ledger.Skipped.ToString(CultureInfo.InvariantCulture) + " record(s) not taken - no store, or no marker of "
            + ArtifactLedger.MinimumMarkerLength.ToString(CultureInfo.InvariantCulture) + " characters or more");

        List<string> refusals = new();
        HashSet<string> visited = new(StringComparer.OrdinalIgnoreCase);
        foreach (ArtifactSweepStep step in ArtifactSweepPolicy.Assess(settings).Steps)
        {
            visited.Add(step.Store);
            IReadOnlyList<LedgerEntry> entries = ledger.For(step.Store);
            if (!step.MayDelete)
            {
                if (entries.Count > 0)
                {
                    output("ledger " + stage + ": " + entries.Count.ToString(CultureInfo.InvariantCulture)
                        + " item(s) recorded in a store no test may delete from - not looked up, as no sweep opens such a store");
                }

                continue;
            }

            LedgerSweepTally tally;
            try
            {
                tally = LiveOutlookTestMailer.SweepLedgerEntries(step.Store, entries, mayDelete: true, stage);
            }
            catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex))
            {
                string failed = "LEDGER SWEEP: the " + entries.Count.ToString(CultureInfo.InvariantCulture) + " item(s) this run recorded in '"
                    + step.Store + "' were not looked up " + stage + " (" + ex.GetType().Name + ": " + ex.Message
                    + ") - zero artifacts is not proven";
                output(failed);
                refusals.Add(failed);
                continue;
            }

            output(tally.Line());
            string? refusal = tally.Refusal();
            if (refusal != null)
            {
                output(refusal);
                refusals.Add(refusal);
            }
        }

        int unvisited = all.Count(e => !visited.Contains(e.Store));
        if (unvisited > 0)
        {
            string refusal = "LEDGER SWEEP: " + unvisited.ToString(CultureInfo.InvariantCulture)
                + " item(s) this run recorded are in a store the sweep does not visit, so nothing looked them up " + stage
                + " - zero artifacts is not proven";
            output(refusal);
            refusals.Add(refusal);
        }

        return refusals;
    }

    /// <summary>
    /// The end of a collection, called by <see cref="LiveStoreCountTripwire.CollectionFinished"/> after the fixture let go
    /// of what it held.
    /// <para>
    /// When an OUTLOOK.EXE ended unexpectedly (<see cref="LiveOutlookCrashWatch"/>), the run's items are swept in the
    /// Outlook that answers now, Outlook is restarted through the tested helper (<see cref="LiveOutlookRestart.Restart"/>,
    /// which ends no process), and they are swept again: after a crash only a new Outlook lists every item, and an item
    /// whose EntryID nobody had is found by the sweep of the folders alone.
    /// </para>
    /// <para>
    /// Otherwise it sweeps only when <paramref name="sweepRegardless"/> says so, which is at the run's last collection, so
    /// that every run ends with the proof. The one exception is a run that puts mails there for the next run to read
    /// (<see cref="LiveKeptItems"/>). Throws every refusal together at the end.
    /// </para>
    /// </summary>
    /// <param name="settings">The run's settings.</param>
    /// <param name="collectionName">The collection that ended, for the lines.</param>
    /// <param name="sweepRegardless">Whether to sweep when no Outlook ended unexpectedly: true at the run's last collection.</param>
    /// <param name="output">Where the lines go. The guest runner reads them from the console.</param>
    public static void AtCollectionEnd(LiveTestSettings settings, string collectionName, bool sweepRegardless, Action<string> output)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentException.ThrowIfNullOrWhiteSpace(collectionName);
        ArgumentNullException.ThrowIfNull(output);
        if (LiveWriteAccess.RefusesEveryWrite(settings.MachineProfile))
        {
            // No test may write on this machine, so there is nothing to sweep, and its Outlook is not restarted. This return
            // also keeps this method out of T1's walk of the tests that may write nothing
            // (ReadOnlyProductApi.GatedTestCalls, held by ReadOnlyLiveTestTests): only the argument checks may come before
            // it.
            return;
        }

        IReadOnlyList<OutlookEnd> ends = LiveOutlookCrashWatch.TakeUnexpectedEnds();
        if (ends.Count == 0 && !sweepRegardless)
        {
            return;
        }

        if (ends.Count == 0 && LiveKeptItems.Why is string why)
        {
            // An unexpected end of Outlook sweeps them all the same.
            output(LiveKeptItems.Line(LiveRunMarker.Current, why));
            return;
        }

        List<string> refusals = new();
        if (ends.Count == 0)
        {
            Collect(refusals, () => ProveNoTaggedArtifactRemains(settings, output, LedgerSweepTally.AfterTheFolders));
        }
        else
        {
            output(EndedLine(collectionName, ends));
            Collect(refusals, () => ProveNoTaggedArtifactRemains(settings, output, LedgerSweepTally.AfterAnUnexpectedEnd));
            string? notRestarted = Restart(settings, collectionName, output);
            if (notRestarted != null)
            {
                output(notRestarted);
                refusals.Add(notRestarted);
            }
            else
            {
                // One may have ended on the way. The sweep below runs in the Outlook that was started after it.
                ends = LiveOutlookCrashWatch.TakeUnexpectedEnds();
                if (ends.Count > 0)
                {
                    output(EndedLine(collectionName, ends));
                }

                Collect(refusals, () => ProveNoTaggedArtifactRemains(settings, output, LedgerSweepTally.AfterRestart));
                IReadOnlyList<OutlookEnd> again = LiveOutlookCrashWatch.TakeUnexpectedEnds();
                if (again.Count > 0)
                {
                    string ended = OutlookEndedUnexpectedly + " AGAIN while the run's items were swept after the restart, in the collection '"
                        + collectionName + "': " + string.Join(", ", again.Select(e => e.Describe())) + " - zero artifacts is not proven";
                    output(ended);
                    refusals.Add(ended);
                }
            }
        }

        Collect(refusals, () => ProveNoContactOutsideTheHub(settings, output));
        if (refusals.Count > 0)
        {
            throw new InvalidOperationException(string.Join(Environment.NewLine, refusals));
        }
    }

    /// <summary>The words a refusal starts with when a tagged contact or appointment stands outside the hub.</summary>
    public const string ContactOutsideTheHub = "TAGGED CONTACT OR APPOINTMENT OUTSIDE THE HUB";

    /// <summary>
    /// No store but the hub may hold a tagged contact, contact group or appointment: Outlook can put the birthday of a
    /// contact in the calendar of another store than the contact's own. This only reads. One that is found fails the run and
    /// stays where it is. Another store in which a test may write contacts was swept before this.
    /// </summary>
    private static void ProveNoContactOutsideTheHub(LiveTestSettings settings, Action<string> output)
    {
        IReadOnlyList<string> refusals = JudgeContactsOutsideTheHub(
            LiveOutlookTestMailer.ReadContactsOutsideTheHub(settings.TestHubStoreDisplayName), LiveStoreWriteGuard.Build(settings), output);
        if (refusals.Count > 0)
        {
            throw new InvalidOperationException(string.Join(Environment.NewLine, refusals));
        }
    }

    /// <summary>
    /// One line per store, in the form the guest runner reads, and the refusals: a tagged item, or a store or folder that
    /// could not be read, which is not proven empty. A store that <paramref name="allowlist"/> grants contacts was swept, so
    /// one that is still there is one the sweep did not take.
    /// </summary>
    internal static IReadOnlyList<string> JudgeContactsOutsideTheHub(
        IReadOnlyList<ContactsElsewhere> stores, StoreWriteAllowlist allowlist, Action<string> output)
    {
        ArgumentNullException.ThrowIfNull(stores);
        ArgumentNullException.ThrowIfNull(allowlist);
        ArgumentNullException.ThrowIfNull(output);
        List<string> refusals = new();
        foreach (ContactsElsewhere store in stores)
        {
            if (store.PassedOver != null)
            {
                output("contacts and calendars of '" + store.Store + "': not looked in - " + store.PassedOver);
                continue;
            }

            bool swept = allowlist.HoldsTestContacts(store.Store);
            string tagged = store.Tagged.ToString(CultureInfo.InvariantCulture);
            if (store.NotRead == null || store.Tagged > 0)
            {
                output("sweep[" + store.Store + "]: taggedArtifacts=" + tagged + " - contacts and calendars, "
                    + (swept ? "after the sweep" : "COUNTED, NOT SWEPT (not the hub)"));
            }

            if (store.Tagged > 0)
            {
                refusals.Add(ContactOutsideTheHub + ": " + tagged + " in '" + store.Store + "', left where it is. A test's contact, or the "
                    + "birthday Outlook made of it, is " + (swept ? "still there after the sweep" : "in a mailbox no test may write to")
                    + ". Take it out by hand before running again.");
            }

            if (store.NotRead != null)
            {
                refusals.Add("CONTACTS NOT PROVEN: '" + store.Store + "' - " + store.NotRead + " - so nothing says it holds no tagged contact or appointment");
            }
        }

        foreach (string refusal in refusals)
        {
            output(refusal);
        }

        return refusals;
    }

    /// <summary>"OUTLOOK ENDED UNEXPECTEDLY in the collection 'X': pid 6068 with exit code 0xC0000005 - ...", for the run's log.</summary>
    internal static string EndedLine(string collectionName, IReadOnlyList<OutlookEnd> ends)
    {
        ArgumentNullException.ThrowIfNull(ends);
        return OutlookEndedUnexpectedly + " in the collection '" + collectionName + "': " + string.Join(", ", ends.Select(e => e.Describe()))
            + " - the run's items are swept now, and again once Outlook has been restarted";
    }

    /// <summary>Restarts Outlook for the second sweep. Null when a new Outlook runs, otherwise the line that says why not.</summary>
    private static string? Restart(LiveTestSettings settings, string collectionName, Action<string> output)
    {
        string scenario = "the sweep at the end of the collection '" + collectionName + "', which sweeps again in a new Outlook after one ended unexpectedly";
        try
        {
            return LiveOutlookRestart.Restart(settings, scenario, output) == null
                ? OutlookNotRestarted + " after it ended unexpectedly in the collection '" + collectionName
                    + "': the stop stood aside for a person at the keyboard - zero artifacts is not proven"
                : null;
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            return OutlookNotRestarted + " after it ended unexpectedly in the collection '" + collectionName + "' (" + ex.GetType().Name + ": "
                + ex.Message + ") - zero artifacts is not proven";
        }
    }

    /// <summary>Runs one sweep and keeps its refusal, so that the next step still runs.</summary>
    private static void Collect(List<string> refusals, Action sweep)
    {
        try
        {
            sweep();
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex))
        {
            // The mailer's thread wraps what it threw in "Test mailer operation failed."; the reason is inside.
            refusals.Add(ex.GetBaseException().Message);
        }
    }

    /// <summary>Counts the tagged items in one store. Read-only.</summary>
    public static int CountTagged(LiveTestSettings settings, string store)
    {
        return LiveOutlookTestMailer.CountTaggedArtifacts(store, TagText, FoldersFor(settings));
    }

    /// <summary>Purges one store that the plan says may be purged, until its count stays at zero.</summary>
    public static void PurgeUntilStableZero(LiveTestSettings settings, string store)
    {
        if (!SweepsByRecordedMarkers(settings))
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, TagText);
            return;
        }

        int[] folders = LiveOutlookTestMailer.HubSweepFolderIdsWithArchive;
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, LiveRunMarker.Current, folderIds: folders);
        foreach (string prior in LiveRunMarker.Prior)
        {
            if (LiveOutlookTestMailer.CountTaggedArtifacts(store, prior, folders) > 0)
            {
                LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, prior, folderIds: folders);
            }
        }
    }

    /// <summary>
    /// On the Exchange VM's test account only, before any test writes: reads the hub's tagged items by recorded marker, in
    /// that machine's copy and in the server's. This only reads. It throws, which refuses the run, when a tagged item in
    /// either carries no marker of this run or of a recorded earlier one.
    /// </summary>
    public static void CheckHubBeforeTheRun(LiveTestSettings settings, Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);
        if (!SweepsByRecordedMarkers(settings))
        {
            return;
        }

        string hub = settings.TestHubStoreDisplayName;
        int[] folders = LiveOutlookTestMailer.HubSweepFolderIdsWithArchive;
        int total = LiveOutlookTestMailer.CountTaggedArtifacts(hub, TagText, folders);
        TestFolderReading testFolders = LiveOutlookTestMailer.ReadTestFolders(hub);
        Dictionary<string, int> byMarker = new(StringComparer.Ordinal);
        foreach (string marker in new[] { LiveRunMarker.Current }.Concat(LiveRunMarker.Prior))
        {
            byMarker[marker] = total == 0 ? 0 : LiveOutlookTestMailer.CountTaggedArtifacts(hub, marker, folders);
        }

        Judge(hub, HubLeftovers.From(total, byMarker, testFolders.Standing + testFolders.EmptyInDeletedItems, LiveRunMarker.Current));

        (string profile, byte[] storeId) = LiveOutlookTestMailer.ReadStoreAddress(hub);
        Judge(hub + ", on the server", ServerCopySweep.Leftovers(
            MapiMailbox.Use(profile, storeId, onServer: true, forWriting: false, mailbox => mailbox.Read()), LiveRunMarker.Current, LiveRunMarker.Prior));

        void Judge(string where, HubLeftovers leftovers)
        {
            report("[artifacts] " + leftovers.Describe(where));
            string? refusal = leftovers.Refusal(where);
            if (refusal != null)
            {
                throw new InvalidOperationException(refusal);
            }
        }
    }
}

/// <summary>What the hub held before a run, by recorded marker: what <see cref="LiveArtifactSweep.CheckHubBeforeTheRun"/> decides on.</summary>
/// <param name="Total">Tagged items in the hub's sweep folders.</param>
/// <param name="FromRecordedRuns">Of those, the ones with the marker of an earlier recorded run, by marker.</param>
/// <param name="FromThisRun">Of those, the ones with this run's marker; none, before the run.</param>
/// <param name="TestFolders">Test folders in the hub.</param>
public sealed record HubLeftovers(int Total, IReadOnlyDictionary<string, int> FromRecordedRuns, int FromThisRun, int TestFolders)
{
    /// <summary>The phrase the refusal carries.</summary>
    public const string Unrecorded = "TAGGED ITEM OF NO RECORDED RUN IN THE HUB";

    /// <summary>Whether any test item or test folder is there.</summary>
    public bool Any => Total > 0 || TestFolders > 0;

    /// <summary>Tagged items whose marker is not recorded anywhere.</summary>
    public int OfNoRecordedRun => Math.Max(0, Total - FromThisRun - FromRecordedRuns.Values.Sum());

    /// <summary>Makes the reading from the counts per marker; <paramref name="current"/> is this run's marker.</summary>
    public static HubLeftovers From(int total, IReadOnlyDictionary<string, int> byMarker, int testFolders, string current)
    {
        ArgumentNullException.ThrowIfNull(byMarker);
        Dictionary<string, int> prior = byMarker
            .Where(kv => !string.Equals(kv.Key, current, StringComparison.Ordinal) && kv.Value > 0)
            .ToDictionary(kv => kv.Key, kv => kv.Value, StringComparer.Ordinal);
        int fromThisRun = byMarker.TryGetValue(current, out int mine) ? mine : 0;
        return new HubLeftovers(total, prior, fromThisRun, testFolders);
    }

    /// <summary>One line for the run's log: counts and markers, never a subject.</summary>
    public string Describe(string hub)
    {
        if (!Any)
        {
            return "hub '" + hub + "' before the run: no tagged item, no test folder.";
        }

        string recorded = FromRecordedRuns.Count == 0
            ? "none of recorded runs"
            : string.Join(", ", FromRecordedRuns.Select(kv => kv.Value.ToString(CultureInfo.InvariantCulture) + " of " + kv.Key))
                + " - left for this run's sweep, which takes them back by marker";
        return "hub '" + hub + "' before the run: " + Total.ToString(CultureInfo.InvariantCulture) + " tagged item(s) - "
            + recorded + "; " + OfNoRecordedRun.ToString(CultureInfo.InvariantCulture) + " of no recorded run; "
            + TestFolders.ToString(CultureInfo.InvariantCulture) + " test folder(s), which the sweep removes.";
    }

    /// <summary>The refusal, or null. Only a tagged item of no recorded run refuses.</summary>
    public string? Refusal(string hub)
    {
        if (OfNoRecordedRun == 0)
        {
            return null;
        }

        return "REFUSING to run the live tier: " + Unrecorded + " - '" + hub + "' holds " + OfNoRecordedRun.ToString(CultureInfo.InvariantCulture)
            + " item(s) carrying the live-tier tag and neither this run's marker nor any marker the host recorded for an earlier "
            + "run (Testbed/host/Invoke-LiveTierOnGuest.ps1 hands those in). Nothing will delete them - a sweep takes back only "
            + "items of a recorded run, never by a subject pattern - so this run's zero-artifact proof could not pass. Find the "
            + "run that made them in the host's run ledger and hand its marker in, or leave them to the maintainer.";
    }
}

/// <summary>
/// The tagged items that each store the sweep may not delete from held before the run, so that one that was there already is
/// reported and left alone, while one that arrives during the run still fails it. Counted once per process, before any test
/// writes, on the Exchange VM's test account only. Everywhere else it is empty, and such a store must hold none.
/// </summary>
public static class LiveArtifactBaseline
{
    private static readonly object Gate = new();
    private static IReadOnlyDictionary<string, int> _current = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The counts by store, less the confirmed removals made after them (<see cref="ConfirmedRemovals"/>). Empty until
    /// <see cref="Capture"/> ran.
    /// </summary>
    public static IReadOnlyDictionary<string, int> Current
    {
        get
        {
            lock (Gate)
            {
                return AdjustedFor(_current, ConfirmedRemovals.Current);
            }
        }
    }

    /// <summary>
    /// <paramref name="counts"/> with one less for each confirmed removal in a store, never below zero. A removal in a store
    /// that the counts do not name changes nothing.
    /// </summary>
    public static IReadOnlyDictionary<string, int> AdjustedFor(IReadOnlyDictionary<string, int> counts, IEnumerable<ConfirmedRemoval> removals)
    {
        ArgumentNullException.ThrowIfNull(counts);
        ArgumentNullException.ThrowIfNull(removals);
        Dictionary<string, int> adjusted = new(counts, StringComparer.OrdinalIgnoreCase);
        foreach (ConfirmedRemoval removal in removals)
        {
            if (removal != null && adjusted.TryGetValue(removal.Store, out int count))
            {
                adjusted[removal.Store] = Math.Max(0, count - 1);
            }
        }

        return adjusted;
    }

    /// <summary>Counts the tagged items of every store the sweep may not delete from. This only reads.</summary>
    public static void Capture(LiveTestSettings settings, Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);
        if (!LiveArtifactSweep.SweepsByRecordedMarkers(settings))
        {
            return;
        }

        Dictionary<string, int> counts = new(StringComparer.OrdinalIgnoreCase);
        foreach (ArtifactSweepStep step in ArtifactSweepPolicy.Assess(settings).Steps.Where(s => !s.MayDelete))
        {
            counts[step.Store] = LiveArtifactSweep.CountTagged(settings, step.Store);
        }

        lock (Gate)
        {
            _current = counts;
        }

        report("[artifacts] before the run, in stores no test may write to: " + (counts.Count == 0
            ? "none watched"
            : string.Join(", ", counts.Select(kv => "'" + kv.Key + "' " + kv.Value.ToString(CultureInfo.InvariantCulture) + " tagged item(s)")))
            + " - present before the run, left alone, and the sweep fails only on a change.");
    }
}
