using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live half of the artifact sweep - what <see cref="ArtifactSweepPolicy"/> is handed to count and
/// purge with - and, on the Exchange VM's test account, the two things a real mailbox adds to it
/// (2026-10-08, the Phase 2 write-safety design; the server's copy since 2026-12-28):
/// <list type="bullet">
/// <item><b>The purge takes only items of a RECORDED run</b>: the tag AND this run's marker, then the tag
/// AND each earlier run's marker the host recorded and handed in (<see cref="LiveRunMarker.Prior"/>) - an
/// aborted run's leftovers are taken back by the next run, by marker, never by a subject pattern. Every
/// delete is the mailer's tested one: an item is found by its subject, deleted by its EntryID, and only
/// when its subject carries both strings; Deleted Items is swept last, so a deleted test item is purged
/// from there too.</item>
/// <item><b>Then the mailbox as the server holds it</b> (<see cref="SweepThroughMapi"/>), by the same
/// rule: Outlook shows that machine's own copy, which can miss what the server holds.</item>
/// <item><b>Before the run, the hub is read</b>, the copy and the server's (<see cref="CheckHubBeforeTheRun"/>):
/// leftovers of recorded runs are reported and left for this run's sweep; a tagged item that carries no recorded
/// marker REFUSES the run - nothing will delete it, so the run's own zero-artifact proof could never pass.</item>
/// </list>
/// Test folders go first, deepest first and only when every item in them carries the tag
/// (<see cref="LiveOutlookTestMailer.DeleteTestFolders"/>), on every machine: their items land in Deleted Items, which the
/// items' sweep empties of them.
/// Everywhere else the sweep is what it always was: tag-matched, over the default folders.
/// </summary>
public static class LiveArtifactSweep
{
    /// <summary>
    /// What a count matches: the live-tier tag without its brackets (the DASL restriction matches a plain
    /// fragment). The same text the two sweeps always spelled out; <c>T1/CorpusTagSeparationTests</c> pins
    /// the corpus apart from it.
    /// </summary>
    public const string TagText = LiveOutlookTestMailer.TagText;

    /// <summary>
    /// The folders counted and swept on the Exchange VM: the hub's set with its archive folder, and Junk
    /// Email (23) - Exchange Online may file a self-sent test mail there, where no PST guest ever puts one -
    /// before Deleted Items, which stays last so the final pass purges what the others moved there. Contacts (10)
    /// and the Calendar (9), in that order, are the hub's alone (<see cref="LiveOutlookTestMailer.FoldersToSweep"/>).
    /// </summary>
    public static readonly int[] ExchangeFolders = { 16, 6, 5, 39, 4, 23, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>True on the machine whose hub is a real Exchange account (the Exchange VM's test account).</summary>
    public static bool SweepsByRecordedMarkers(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount;
    }

    /// <summary>
    /// The folders counted and swept: there, the hub's set WITH its archive folder (a test account's
    /// archive is small, and archive_mail writes to it); elsewhere the mailer's default set.
    /// </summary>
    public static int[]? FoldersFor(LiveTestSettings settings)
    {
        return SweepsByRecordedMarkers(settings) ? ExchangeFolders : null;
    }

    /// <summary>
    /// The post-suite proof (S3) both sweeping suites run - LiveDraftTests and LiveSendTests, also run explicitly
    /// after the full suite: NO item tagged as a test artifact, from this or any earlier run, remains in
    /// Drafts/Inbox/Sent/Outbox/Deleted or the SYNC ISSUES subtree (Sync Issues, Conflicts, Local Failures, Server
    /// Failures - widened in soak fix 15 after a tagged item was found stranded in the hub's Local Failures folder,
    /// where nothing had ever swept) of ANY store. Self-send copies of earlier collections can MATERIALIZE with lag
    /// (Phase-2/Phase-4 documented race; worst on a store mid-resync), outliving their test's stable-zero window -
    /// such stragglers are purged here first (S3-legal: tag-matched), then stable zero is asserted. Counts only (S4).
    /// <para>
    /// WHICH stores are visited, and which of them may be purged, is <see cref="ArtifactSweepPolicy"/>'s decision and
    /// not this one's. It walks the COUNT TRIPWIRE'S OWN watched set - the primaries, the delegate/shared mailboxes
    /// and the declared bystanders - so the two guards cover one set rather than two overlapping ones. Everything the
    /// allowlist refuses a delete on is COUNTED and left alone, and a non-zero count in one of those FAILS the run
    /// rather than being tidied away: nothing else would report it, because the count tripwire fires on a decrease and
    /// an artifact arriving is an increase. On the Exchange VM's test account (2026-10-08) the purge takes the tag AND
    /// a recorded run's marker only, and a store nothing may write to may keep the tagged items it held before the run
    /// (<see cref="LiveArtifactBaseline"/>). The one copy of the two suites' test bodies (Q154).
    /// </para>
    /// <para>
    /// <b>Then the ledger</b> (stream K2, question 9 (a), decided by the coordinator on 2026-12-16): every item this
    /// process recorded by its EntryID (<see cref="LiveArtifactLedger"/>) is looked up in each store the plan may delete
    /// from, and removed when it still opens (<see cref="SweepLedger"/>). The folders' sweep reads tables, and after the
    /// crash of 2026-12-16 a tagged item opened by its EntryID while no table listed it. Every refusal of either half is
    /// thrown together, once both have run.
    /// </para>
    /// </summary>
    /// <param name="settings">The run's settings.</param>
    /// <param name="output">Where every line goes.</param>
    /// <param name="stage">When the ledger's half runs, for its lines: <see cref="LedgerSweepTally.AfterTheFolders"/> unless the run's end says otherwise.</param>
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
    /// The hub's mailbox as the server holds it, on the Exchange VM: read, given <paramref name="catchUp"/> to follow what the
    /// run deleted in Outlook a moment ago, then swept of what a recorded run left there (<see cref="ServerCopySweep"/>).
    /// Returns the refusal, or null. A test guest, which has no server, tries the same deletes on its mail file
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

    /// <summary>The words a line starts with when an OUTLOOK.EXE ended other than through the suite's stop; the guest runner reads them.</summary>
    public const string OutlookEndedUnexpectedly = "OUTLOOK ENDED UNEXPECTEDLY";

    /// <summary>The words a line starts with when Outlook could not be restarted for the second sweep; the guest runner fails the run on them.</summary>
    public const string OutlookNotRestarted = "OUTLOOK NOT RESTARTED";

    /// <summary>
    /// THE LEDGER'S HALF OF THE SWEEP (stream K2, question 9 (a)): for each store the plan may delete from, the items the
    /// ledger recorded there are looked up by their EntryIDs and removed when they still open
    /// (<see cref="LiveOutlookTestMailer.SweepLedgerEntries"/>), one line a store. A store no test may delete from is never
    /// opened - the write guard stands before every record of a write, so it should hold none, and a line counts any it
    /// does. Items recorded in a store the plan does not visit at all are a refusal: nothing would look them up. Returns
    /// the refusals; throws nothing of its own.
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
    /// THE END OF A COLLECTION (stream K2, question 9 (a)), from <see cref="LiveStoreCountTripwire.CollectionFinished"/>,
    /// after the fixture let go of what it held. When an OUTLOOK.EXE ended other than through the suite's stop
    /// (<see cref="LiveOutlookCrashWatch"/>) - in any collection, the last or not - the run's items are swept in whatever
    /// Outlook answers now, Outlook is restarted through the tested helper (<see cref="LiveOutlookRestart.Restart"/>:
    /// AGENTS.md's rule 7, nothing killed) and swept again: after the crashes of 2026-12-16 only a new Outlook listed
    /// every item again, and an item nobody had an EntryID for is found by the folders' sweep alone. With no such end the
    /// sweep runs only when <paramref name="sweepRegardless"/> - at the run's last collection, so that every run, a
    /// narrowed one too, ends with both halves of the proof - but for the one run that puts mails there for the next to
    /// read (<see cref="LiveKeptItems"/>). Throws every refusal together at the end.
    /// </summary>
    /// <param name="settings">The run's settings.</param>
    /// <param name="collectionName">The collection that ended, for the lines.</param>
    /// <param name="sweepRegardless">Whether to sweep when no Outlook ended unexpectedly: true at the run's last collection.</param>
    /// <param name="output">Where every line goes; the guest runner reads them from the console.</param>
    public static void AtCollectionEnd(LiveTestSettings settings, string collectionName, bool sweepRegardless, Action<string> output)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentException.ThrowIfNullOrWhiteSpace(collectionName);
        ArgumentNullException.ThrowIfNull(output);
        if (LiveWriteAccess.RefusesEveryWrite(settings.MachineProfile))
        {
            // The machine a Writes=Nothing test is for: no test may write there, so nothing of the run is in a store to
            // sweep, and its Outlook is not restarted. On this return alone the static walk of the Writes=Nothing tests
            // does not follow this method from the tripwire (T1 ReadOnlyProductApi.GatedTestCalls, pinned in
            // ReadOnlyLiveTestTests): nothing may come before it but the argument checks.
            return;
        }

        IReadOnlyList<OutlookEnd> ends = LiveOutlookCrashWatch.TakeUnexpectedEnds();
        if (ends.Count == 0 && !sweepRegardless)
        {
            return;
        }

        if (ends.Count == 0 && LiveKeptItems.Why is string why)
        {
            // A run that puts mails there for the next one to read; an unexpected end of Outlook sweeps them all the same.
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
    /// No store but the hub holds a tagged contact, contact group or appointment: Outlook may put the birthday of a
    /// contact in another store's calendar than the contact's own. Read-only. One that is found fails the run and is left
    /// where it is; a store besides the hub that a test may write contacts in was swept before this.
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
    /// One line a store, in the form the guest runner reads, and the refusals: a tagged item, or a store or folder that
    /// did not read, which is not proven and never zero. A store <paramref name="allowlist"/> grants contacts was swept, and
    /// one still there is what the sweep did not take. Pure.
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

    /// <summary>"OUTLOOK ENDED UNEXPECTEDLY in the collection 'X': pid 6068 with exit code 0xC0000005 - ...", for the run's log. Pure.</summary>
    internal static string EndedLine(string collectionName, IReadOnlyList<OutlookEnd> ends)
    {
        ArgumentNullException.ThrowIfNull(ends);
        return OutlookEndedUnexpectedly + " in the collection '" + collectionName + "': " + string.Join(", ", ends.Select(e => e.Describe()))
            + " - the run's items are swept now, and again once Outlook has been restarted";
    }

    /// <summary>Restarts Outlook for the second sweep; null when a new Outlook runs, else the line that says why not.</summary>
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
            // The mailer's thread wraps what it threw in "Test mailer operation failed."; the reason is underneath.
            refusals.Add(ex.GetBaseException().Message);
        }
    }

    /// <summary>Counts the tagged items in one store. Read-only.</summary>
    public static int CountTagged(LiveTestSettings settings, string store)
    {
        return LiveOutlookTestMailer.CountTaggedArtifacts(store, TagText, FoldersFor(settings));
    }

    /// <summary>Purges one store the plan says may be purged, until its count holds at zero.</summary>
    public static void PurgeUntilStableZero(LiveTestSettings settings, string store)
    {
        if (!SweepsByRecordedMarkers(settings))
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, TagText);
            return;
        }

        int[] folders = ExchangeFolders;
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
    /// Before any test writes, on the Exchange VM's test account only: the hub's tagged items, by recorded
    /// marker, in that machine's copy and in the server's. Read-only. Throws - refusing the run - when a tagged
    /// item in either carries no marker of this run or of a recorded earlier one.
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
        int[] folders = ExchangeFolders;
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

/// <summary>
/// What the hub held before a run, by recorded marker - the decision <see cref="LiveArtifactSweep.CheckHubBeforeTheRun"/>
/// takes, pure so that T1 pins it.
/// </summary>
/// <param name="Total">Tagged items in the hub's sweep folders.</param>
/// <param name="FromRecordedRuns">Of those, the ones carrying an earlier recorded run's marker, by marker.</param>
/// <param name="FromThisRun">Of those, the ones carrying this run's marker (none, before the run).</param>
/// <param name="TestFolders">Test folders in the hub.</param>
public sealed record HubLeftovers(int Total, IReadOnlyDictionary<string, int> FromRecordedRuns, int FromThisRun, int TestFolders)
{
    /// <summary>The phrase the refusal carries.</summary>
    public const string Unrecorded = "TAGGED ITEM OF NO RECORDED RUN IN THE HUB";

    /// <summary>Whether anything of our tests stands there.</summary>
    public bool Any => Total > 0 || TestFolders > 0;

    /// <summary>Tagged items whose marker no record names.</summary>
    public int OfNoRecordedRun => Math.Max(0, Total - FromThisRun - FromRecordedRuns.Values.Sum());

    /// <summary>Builds the reading from per-marker counts; <paramref name="current"/> is this run's marker.</summary>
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

    /// <summary>The refusal, or null: only a tagged item of no recorded run refuses.</summary>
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
/// The tagged items each store the sweep may NOT delete from held before the run - so that a tagged item
/// that was already in a read-only bystander (on the Exchange VM: one in the real mailbox's Sent Items, from the
/// workstation years) is reported and left alone, while one that ARRIVES during the run still fails it.
/// Captured once per process, before any test writes, on the Exchange VM's test account only; empty
/// everywhere else, where every such store must hold none, as before.
/// </summary>
public static class LiveArtifactBaseline
{
    private static readonly object Gate = new();
    private static IReadOnlyDictionary<string, int> _current = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The counts captured, by store, less the confirmed removals made since (<see cref="ConfirmedRemovals"/>,
    /// Q138); empty until <see cref="Capture"/> ran.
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
    /// <paramref name="counts"/> with one taken off a store's count for each confirmed removal made in it - never
    /// below zero, and a store the counts do not name is left out. Pure, so T1 pins it.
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

    /// <summary>Counts the tagged items of every store the sweep may not delete from. Read-only.</summary>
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
