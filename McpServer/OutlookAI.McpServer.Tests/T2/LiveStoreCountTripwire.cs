// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.ExceptionServices;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The guard against lost mail. It counts every folder of every configured mailbox before the first live test and again after the
/// last one, in the accounts and in the shared mailboxes that tests may only read. <see cref="StoreCountTripwire"/> compares the
/// two, and anything that left a mailbox other than the test mailbox fails the run.
/// <para>
/// Contacts folders and calendars are listed whole, with their subfolders, so that a contact that is gone or changed and an
/// appointment that is gone fail the run too (<see cref="CensusFolderKind"/>). Mail folders are also read item by item, as far as
/// <see cref="CensusIdentityPlan"/> has room for them, so that a failure can say which items left. The later counts read the same
/// folders item by item as the first one: a folder that was read in two different ways cannot be compared.
/// </para>
/// <para>
/// No live test runs when this guard could not do its work. <see cref="TripwireWatchSoundness"/> refuses settings that let the
/// tests write in a mailbox they say nobody writes in, and a mailbox that cannot be counted refuses the run, because nobody could
/// show that it was left alone. Every live fixture calls <see cref="EnsureBaseline"/> in its constructor and
/// <see cref="CollectionFinished"/> in its Dispose. The comparison comes when the last guarded collection of this run ends;
/// <see cref="LiveTierRunPlan"/> knows from the filtered list which one that is.
/// </para>
/// <para>
/// Every live collection passes here, so this is also where <see cref="LiveOutlookPreflight"/> asks whether Outlook answers.
/// Connecting to an Outlook that hangs can take 15 minutes.
/// </para>
/// </summary>
public static class LiveStoreCountTripwire
{
    private static readonly object Gate = new();
    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>>? _baseline;
    private static string? _hub;
    private static IReadOnlyList<string> _lazyHierarchyStores = Array.Empty<string>();
    private static IReadOnlyList<string> _testContactStores = Array.Empty<string>();
    private static bool _verified;

    /// <summary>
    /// The settings of the first guarded fixture. At the end of every collection they say where to remove the run's items, and how
    /// to restart Outlook when it ended unexpectedly (<see cref="LiveArtifactSweep.AtCollectionEnd"/>).
    /// </summary>
    private static LiveTestSettings? _settings;

    /// <summary>
    /// How often this machine may look again at a suspected loss, from the machine profile in the settings. Kept here, so that one
    /// run counts and looks again by the same rules.
    /// </summary>
    private static TripwireRetryPolicy _policy = TripwireRetryPolicy.None;

    /// <summary>
    /// One connection to Outlook for the whole run. An Outlook that the tests started ends by itself about 11.5 minutes after
    /// the last connection to it is gone, and every later call then fails with "RPC server is unavailable".
    /// <see cref="Verify"/> lets go of it. Nothing here ever ends Outlook.
    /// </summary>
    private static OutlookComSession? _keepAlive;

    /// <summary>True once a baseline exists for this process.</summary>
    public static bool HasBaseline
    {
        get
        {
            lock (Gate)
            {
                return _baseline != null;
            }
        }
    }

    /// <summary>
    /// The test mailbox, which the comparison leaves out, or an empty string when it leaves none out. Its contents change
    /// because the tests write there and clean up after themselves. On a machine where no test may write
    /// (<see cref="LiveWriteAccess.RefusesEveryWrite"/>) it is compared item by item like every other mailbox, because there it
    /// can hold real mail: an item that left it fails the run, one that arrived is noted, and
    /// <see cref="TripwireWatchSoundness"/> counts it as a mailbox that can fail the run.
    /// </summary>
    public static string ExemptHub(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return settings.RefusesEveryWrite ? string.Empty : settings.TestHubStoreDisplayName;
    }

    /// <summary>
    /// The watched mailboxes besides the test mailbox in which a test may write contacts
    /// (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>). The comparison leaves out their contacts and calendars, as it
    /// does those of the test mailbox, and nothing else of them.
    /// </summary>
    public static IReadOnlyList<string> TestContactStores(LiveTestSettings settings)
    {
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
        return WatchedStores(settings).Where(s => !allowlist.IsHub(s) && allowlist.HoldsTestContacts(s)).ToList();
    }

    /// <summary>
    /// The mailboxes this guard watches: every configured account, every shared mailbox and every declared bystander. The
    /// bystanders are added here, so that naming one as a bystander is enough to have it watched, also when it is missing among
    /// the accounts. <see cref="TripwireWatchSoundness"/> refuses the run when one is not in this list.
    /// </summary>
    public static IReadOnlyList<string> WatchedStores(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        List<string> stores = new(settings.ExpectedStoreDisplayNames);
        foreach (string other in
            settings.ExpectedDelegateStoreDisplayNames.Concat(settings.BystanderStoreDisplayNames))
        {
            if (!stores.Any(s => string.Equals(s, other, StringComparison.OrdinalIgnoreCase)))
            {
                stores.Add(other);
            }
        }

        return stores;
    }

    /// <summary>
    /// Takes the first count, once per process. Throws when a watched mailbox cannot be counted, and then no live test runs.
    /// </summary>
    public static void EnsureBaseline(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        lock (Gate)
        {
            // First, because it needs no Outlook: a T1 test hands this method settings that contradict themselves and sees the
            // refusal. So the allowlist here is built from the settings handed in, and not from those of the machine. It refuses
            // settings that let the tests write in a declared bystander, and settings with no watched mailbox that could fail the
            // run: every run would then report 0 failures, and say nothing.
            TripwireWatchReport watch = TripwireWatchSoundness.Require(
                WatchedStores(settings), LiveStoreWriteGuard.Build(settings), settings.BystanderStoreDisplayNames);

            // Before anything connects to Outlook, which can take 15 minutes when Outlook hangs. Asked at every collection, because
            // it costs microseconds and Outlook can stop answering in the middle of a run.
            LiveOutlookPreflight.Require();

            // Neither needs Outlook, and each does its work once per process. They stand here because every run passes here,
            // whatever its filter leaves out. Without the second one the waits for a mail do not have Outlook fetch again, and
            // a mail that a test sent can stay in the mail sink until the test gives up.
            LiveCorpusFreshness.EnsureFresh(settings);
            LiveMailSink.EnsureReachable(settings);

            // What the end of each collection cleans up with, and every OUTLOOK.EXE that runs now, so that one that ends
            // unexpectedly is seen.
            _settings ??= settings;
            LiveOutlookCrashWatch.Observe();

            if (_baseline != null)
            {
                return;
            }

            // On the Exchange VM the tests write in a mailbox that no checkpoint brings back. So the host must have recorded
            // this run's marker, the test mailbox may hold no tagged item of a run that nobody recorded, and what the other
            // mailboxes hold already is noted, so that the clean-up judges what this run did. All three only read, and do
            // nothing on another machine.
            LiveRunMarker.RequireRecordedOnExchange(settings);
            LiveArtifactSweep.CheckHubBeforeTheRun(settings, line => Console.WriteLine(line));
            LiveArtifactBaseline.Capture(settings, line => Console.WriteLine(line));

            _hub = ExemptHub(settings);
            _lazyHierarchyStores = settings.ExpectedDelegateStoreDisplayNames.ToList();
            _testContactStores = TestContactStores(settings);

            // Looking again tells a loss by the tests from a change by a person, a rule, a retention policy or Exchange. A machine
            // with none of those gets no second look, and neither does a run that another run started to check its own finding.
            _policy = TripwireRetryPolicy.For(settings.MachineProfile, TripwireReRunDriver.IsReRunChild);

            // Before the first call to Outlook, so that a run with another machine's settings says so at the top of its log.
            Console.WriteLine("[tripwire] live-test settings: " + settings.Describe() + ".");
            Console.WriteLine("[tripwire] " + watch.Describe() + ".");
            Console.WriteLine("[tripwire] retry " + _policy.Describe() + ".");
            try
            {
                _keepAlive = OutlookComSession.Connect(allowStartingOutlook: true);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                throw new InvalidOperationException(
                    "REFUSING to run the live tier: Outlook could not be reached for the count tripwire ("
                    + ex.GetType().Name + ").", ex);
            }

            // The connection above may have started an Outlook, and then that one is watched too.
            LiveOutlookCrashWatch.Observe();
            try
            {
                // At the end, mail that an earlier run left in the Outbox looks like mail that this run did not clean up. So
                // the Outbox is checked now, before any collection sends.
                LiveMailSink.EnsureOutboxDrained(_keepAlive!, settings);

                // On the Exchange VM the test mailbox stands in the profile twice: as its own account, and as an online mailbox
                // that Exchange adds because the real account there has full access to it. This refuses the run unless the
                // configured name is the account's own mailbox and no two of the watched mailboxes are the same one. Other
                // machines return at once.
                LiveMailboxIdentity.Require(settings, WatchedStores(settings), line => Console.WriteLine(line));
            }
            catch
            {
                _keepAlive?.Dispose();
                _keepAlive = null;
                throw;
            }

            Stopwatch stopwatch = Stopwatch.StartNew();
            CensusPass pass = Capture(WatchedStores(settings), "baseline", _hub, null);
            stopwatch.Stop();
            _baseline = pass.Census;
            Console.WriteLine(
                $"[tripwire] baseline: {_baseline.Count} stores, "
                + $"{_baseline.Values.Sum(f => f.Count)} folders of mail, contacts and appointments, {pass.Describe()}, "
                + $"{stopwatch.ElapsedMilliseconds} ms.");
        }
    }

    /// <summary>
    /// What every live fixture calls as its collection ends. It cleans up, and it checks the run when no guarded collection comes
    /// after this one. Which collection is the last depends on the run's filter: a run of one test class ends with that class's
    /// collection, and a whole run with <see cref="LiveCollections.Lifecycle"/>.
    /// <para>
    /// When the order is not known (<see cref="GuardedCollectionPosition.Unknown"/>), it checks the run and keeps the first
    /// count, so that the end of every later collection is checked as well. That costs one count for each collection; a run
    /// that nobody checked would be worse.
    /// </para>
    /// <para>
    /// <b>Cleaning up comes first</b> (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). After an unexpected end of Outlook the
    /// run's items are removed, Outlook is restarted, and they are looked for and removed again. At the run's last collection
    /// they are removed whatever happened. The count is taken even when the clean-up refused, and then both refusals are thrown
    /// together.
    /// </para>
    /// </summary>
    public static void CollectionFinished(string collectionName)
    {
        ArgumentNullException.ThrowIfNull(collectionName);
        GuardedCollectionPosition position = LiveTierRunPlan.PositionOf(collectionName);
        LiveTestSettings? settings;
        lock (Gate)
        {
            settings = _baseline == null ? null : _settings;
        }

        Exception? sweepFailure = null;
        if (settings != null)
        {
            try
            {
                LiveArtifactSweep.AtCollectionEnd(
                    settings, collectionName, sweepRegardless: position != GuardedCollectionPosition.NotLast, line => Console.WriteLine(line));
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                sweepFailure = ex;
            }
        }

        try
        {
            if (position != GuardedCollectionPosition.NotLast)
            {
                Verify(final: position == GuardedCollectionPosition.Last);
            }
        }
        catch (Exception censusFailure) when (sweepFailure != null && censusFailure is not OutOfMemoryException)
        {
            throw new AggregateException(sweepFailure, censusFailure);
        }

        if (sweepFailure != null)
        {
            ExceptionDispatchInfo.Capture(sweepFailure).Throw();
        }
    }

    /// <summary>
    /// Counts again and compares. Throws when anything left a mailbox other than the test mailbox, naming the mailbox, the folder,
    /// the items and where they went, and how far the evidence goes. Runs once; later calls do nothing.
    /// <para>
    /// A suspected loss goes through <see cref="TripwireRetryLadder"/> first, as often as this machine's
    /// <see cref="TripwireRetryPolicy"/> allows. The summary line says what that did, also when the run passes at the second count.
    /// </para>
    /// <para>
    /// A loss that one more count saw as well and that went away after it is
    /// <see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>. It throws too, because it is the one way in which a real loss
    /// of mail could end in a green run.
    /// </para>
    /// </summary>
    public static void Verify()
    {
        Verify(final: true);
    }

    /// <summary>
    /// The comparison. When <paramref name="final"/> is true, later calls do nothing and the connection to Outlook is let go.
    /// Otherwise the first count stays, to be compared again at the end of the next collection.
    /// </summary>
    private static void Verify(bool final)
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> baseline;
        string hub;
        IReadOnlyList<string> lazyStores;
        IReadOnlyList<string> contactStores;
        TripwireRetryPolicy policy;
        lock (Gate)
        {
            if (_baseline == null || _hub == null || _verified)
            {
                return;
            }

            _verified = final;
            baseline = _baseline;
            hub = _hub;
            lazyStores = _lazyHierarchyStores;
            contactStores = _testContactStores;
            policy = _policy;
        }

        Stopwatch stopwatch = Stopwatch.StartNew();
        CensusPass after = Capture(baseline.Keys.ToList(), "post-run", hub, baseline);
        stopwatch.Stop();

        // Test items of an earlier run that this run removed on purpose; mostly none.
        IReadOnlyList<ConfirmedRemoval> confirmedRemovals = ConfirmedRemovals.Current;
        if (confirmedRemovals.Count > 0)
        {
            Console.WriteLine("[tripwire] confirmed removal(s) this run: " + string.Join(", ", confirmedRemovals.Select(r => "1 in '" + r.Store + "'"))
                + " - each accepted as a departure only from a folder identified item by item, and only when the census saw its tag.");
        }

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(baseline, after.Census, hub, lazyStores, confirmedRemovals, contactStores);
        TripwireRetryReport retry = TripwireRetryReport.NotNeeded();
        if (verdict.Failed)
        {
            // Every further look is one more chance to take a real loss for a change that passed. So TripwireRetryLadder
            // decides how often to look, stops as soon as two counts agree, and prints what it did, whatever comes of it.
            Console.WriteLine("[tripwire] suspected loss - " + policy.Describe() + ".");
            retry = TripwireRetryLadder.Resolve(
                verdict, new LiveRetrySource(baseline, hub, lazyStores, contactStores), policy);
            verdict = new TripwireVerdict(
                retry.Confirmed, verdict.Notes, retry.Confirmed.Count > 0 ? verdict.Attribution : null);
            Console.WriteLine(retry.Describe());
        }

        foreach (string note in verdict.Notes)
        {
            Console.WriteLine("[tripwire] note:" + note);
        }

        Console.WriteLine(
            $"[tripwire] post-run census in {stopwatch.ElapsedMilliseconds} ms ({after.Describe()}); "
            + $"{verdict.Failures.Count} failure(s), {verdict.Notes.Count} note(s); {retry.Summary}.");

        // Lets go of Outlook and never ends it. Only after the last check: an Outlook that the tests started ends by itself some
        // minutes later, and the run is not over before that check.
        if (final)
        {
            OutlookComSession? keepAlive;
            lock (Gate)
            {
                keepAlive = _keepAlive;
                _keepAlive = null;
            }

            keepAlive?.Dispose();
        }

        // For the process that started this run, if there is one, and before the refusal: that one has to tell "the loss came
        // back" from "another test failed". Whatever it cannot read counts as Inconclusive, which fails it.
        TripwireReRunDriver.RecordOwnVerdict(TripwireRunVerdict.RefusalFor(verdict, retry) != null);

        // One call decides and throws, because no test without Outlook can run this method, and an if that is the wrong way round
        // would go unnoticed here. It is given the retry report as well, so that a loss that two counts saw fails the run even
        // when the last count no longer shows it.
        TripwireRunVerdict.Enforce(verdict, retry);
    }

    /// <summary>
    /// What <see cref="TripwireRetryLadder"/> uses in a live run: real counts, a real wait, and a second run in a process of
    /// its own.
    /// </summary>
    private sealed class LiveRetrySource : ITripwireRetrySource
    {
        private readonly Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> _baseline;
        private readonly string _hub;
        private readonly IReadOnlyList<string> _lazyStores;
        private readonly IReadOnlyList<string> _contactStores;

        internal LiveRetrySource(
            Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> baseline,
            string hub,
            IReadOnlyList<string> lazyStores,
            IReadOnlyList<string> contactStores)
        {
            _baseline = baseline;
            _hub = hub;
            _lazyStores = lazyStores;
            _contactStores = contactStores;
        }

        /// <summary>
        /// Waits, and holds up the end of the run. Two counts right after each other would agree on a change that is about to pass.
        /// </summary>
        public void Wait(TimeSpan gap)
        {
            Console.WriteLine(
                "[tripwire] waiting " + gap.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                + " s before the next census.");
            Thread.Sleep(gap);
        }

        /// <summary>
        /// One more count, compared with the same first one. Throws when a mailbox cannot be counted, which fails the run.
        /// </summary>
        public TripwireVerdict ReCensus(int attempt)
        {
            CensusPass again = Capture(
                _baseline.Keys.ToList(),
                "re-census " + attempt.ToString(CultureInfo.InvariantCulture),
                _hub,
                _baseline);
            return StoreCountTripwire.Evaluate(_baseline, again.Census, _hub, _lazyStores, ConfirmedRemovals.Current, _contactStores);
        }

        /// <summary>
        /// The guarded collections that ran. Two counts cannot say who removed something, and the allowlist keeps the tests inside
        /// the test mailbox, so a loss in another one points at this run and at no collection of it. After a run with a filter that
        /// is a short list.
        /// </summary>
        public IReadOnlyList<string> ImplicatedBy(IReadOnlyList<TripwireFailure> persisting)
        {
            IReadOnlyList<string>? ordered = LiveTierRunPlan.Current;
            if (ordered == null)
            {
                return LiveCollections.All;
            }

            List<string> guarded = ordered.Where(LiveCollections.IsGuarded).ToList();
            return guarded.Count > 0 ? guarded : LiveCollections.All;
        }

        /// <summary>
        /// Starts the second run in a process of its own. Inside this one it would meet the fixtures that are just being disposed,
        /// take its first count in the middle of that, and write in a mailbox after everything that cleans up has run. The other
        /// process is an ordinary live run with every guard of its own.
        /// <para>
        /// <see cref="TripwireReRunDriver"/> decides; this only names the collections. A run that gives no answer is
        /// <see cref="TripwireReRunOutcome.Inconclusive"/>, which fails this one.
        /// </para>
        /// </summary>
        public TripwireReRunOutcome ReRun(IReadOnlyList<string> implicated, int attempt)
        {
            Console.WriteLine(
                "[tripwire] escalating to a bounded re-run over the "
                + implicated.Count.ToString(CultureInfo.InvariantCulture) + " collection(s) that ran: "
                + string.Join(", ", implicated) + ". If the same failure(s) come back, the suite is removing "
                + "mail; if they do not, the delta was ambient - and the run fails either way.");
            return TripwireReRunDriver.Run(implicated, attempt);
        }
    }

    /// <summary>
    /// For tests: forgets the first count and the order of the collections together. An order that is left over from one test would
    /// decide whether the next one checks anything.
    /// </summary>
    internal static void ResetForTests()
    {
        lock (Gate)
        {
            _keepAlive?.Dispose();
            _keepAlive = null;
            _baseline = null;
            _hub = null;
            _verified = false;
            _policy = TripwireRetryPolicy.None;
        }

        LiveTierRunPlan.ResetForTests();
    }

    /// <summary>
    /// Counts every watched mailbox, and says how much of it was read item by item.
    /// <para>
    /// <paramref name="repeatOf"/> is null for the first count, and the first count for every later one, which then reads the same
    /// folders item by item.
    /// </para>
    /// </summary>
    private static CensusPass Capture(
        IReadOnlyList<string> stores,
        string phase,
        string hubStoreDisplayName,
        IReadOnlyDictionary<string, IReadOnlyDictionary<string, FolderCensus>>? repeatOf)
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census =
            new(StringComparer.OrdinalIgnoreCase);
        int folders = 0;
        int items = 0;
        foreach (string store in stores)
        {
            CensusIdentityPlan plan = PlanFor(store, hubStoreDisplayName, repeatOf);
            Stopwatch storeClock = Stopwatch.StartNew();
            try
            {
                census[store] = LiveOutlookTestMailer.CaptureMailFolderCensus(store, plan);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // The plan also holds how far the count came, and that is all there is when the count ran into its time limit: it
                // tells a slow folder tree from slow items. The thread that counts may still be running, so the numbers can be a
                // moment old. Nothing is decided by them.
                throw new InvalidOperationException(
                    "REFUSING to run the live tier: the " + phase + " per-store census for '" + store
                    + "' could not be taken (" + ex.GetType().Name + ": " + ex.Message
                    + ") after " + storeClock.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture)
                    + " ms, having reached " + plan.Describe()
                    + ". An unmeasured mailbox cannot be proven untouched.",
                    ex);
            }

            storeClock.Stop();

            // For each mailbox, because a total does not show that one of them takes minutes and the others milliseconds, as a
            // shared mailbox without a copy on this PC can.
            Console.WriteLine(
                "[tripwire] " + phase + " census of '" + store + "': "
                + census[store].Count.ToString(CultureInfo.InvariantCulture) + " folder(s) of mail, contacts and appointments, "
                + plan.Describe() + ", "
                + storeClock.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) + " ms.");

            folders += plan.IdentifiedFolders;
            items += plan.IdentifiedItems;
        }

        return new CensusPass(census, folders, items);
    }

    /// <summary>
    /// How much of one mailbox is read item by item. Of the test mailbox only the counts: the comparison leaves it out, and the
    /// tests change it all the time.
    /// </summary>
    private static CensusIdentityPlan PlanFor(
        string store,
        string hubStoreDisplayName,
        IReadOnlyDictionary<string, IReadOnlyDictionary<string, FolderCensus>>? repeatOf)
    {
        if (string.Equals(store, hubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            return CensusIdentityPlan.CountOnly();
        }

        if (repeatOf == null)
        {
            return CensusIdentityPlan.Baseline();
        }

        return repeatOf.TryGetValue(store, out IReadOnlyDictionary<string, FolderCensus>? was)
            ? CensusIdentityPlan.Repeating(was)
            : CensusIdentityPlan.CountOnly();
    }

    /// <summary>One count, and how much of it was read item by item.</summary>
    private sealed class CensusPass
    {
        internal CensusPass(
            Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census, int folders, int items)
        {
            Census = census;
            IdentifiedFolders = folders;
            IdentifiedItems = items;
        }

        internal Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Census { get; }

        internal int IdentifiedFolders { get; }

        internal int IdentifiedItems { get; }

        internal string Describe()
        {
            return $"identified {IdentifiedFolders} folder(s)/{IdentifiedItems} item(s)";
        }
    }
}
