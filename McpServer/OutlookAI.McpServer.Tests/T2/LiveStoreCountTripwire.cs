// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.ExceptionServices;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live-tier half of <see cref="StoreCountTripwire"/>: one per-store, per-folder
/// census before the first live collection runs and one after the last, over ALL
/// configured stores - the primary accounts AND the delegate/shared mailboxes that are
/// read-only for tests.
/// <para>
/// Contacts folders and calendars are listed whole, subfolders included, so that a contact that is
/// gone or changed and an appointment that is gone fail the run (<see cref="CensusFolderKind"/>).
/// </para>
/// <para>
/// Every mail folder is counted; folders within <see cref="CensusIdentityPlan"/>'s budget are
/// also walked item by item, so a firing can say WHICH items left rather than only how
/// many. The post-run passes repeat the baseline's identity choices rather than re-deciding
/// them, because a folder walked at one end and counted at the other cannot be compared
/// item by item at all.
/// </para>
/// <para>
/// Fail-closed twice over. Before any of it runs, <see cref="TripwireWatchSoundness"/>
/// checks that the stores being watched and the stores the suite may write to still agree
/// with the bystander declaration; a store that is watched AND writable makes "nothing but
/// the suite changes a mailbox here" false in the one place the guard depends on it, so a
/// contradiction there refuses the tier rather than quietly weakening it. Then, like
/// <c>SignatureDirectorySnapshot</c>: if the baseline cannot be taken the live tier REFUSES
/// to run, because an unmeasured mailbox cannot be proven
/// untouched. Every live collection fixture calls <see cref="EnsureBaseline"/> in its
/// constructor (a throw there fails the whole collection) and
/// <see cref="CollectionFinished"/> in its Dispose; the comparison happens when the last
/// guarded collection OF THIS RUN finishes, which <see cref="LiveTierRunPlan"/> works out
/// from the filtered collection list rather than assuming a whole-tier run.
/// </para>
/// <para>
/// Being that single funnel, it is also where <see cref="LiveOutlookPreflight"/> gates the
/// tier on Outlook actually responding - and it needs the gate for its own sake, since the
/// <c>OutlookComSession.Connect</c> below is the call that hung for 10 and then 15 minutes
/// on 2026-08-18.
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
    /// The settings the first guarded fixture passed, so that the end of every collection can sweep the run's items and
    /// restart Outlook after an unexpected end (<see cref="LiveArtifactSweep.AtCollectionEnd"/>, stream K2, question 9 (a)).
    /// </summary>
    private static LiveTestSettings? _settings;

    /// <summary>
    /// The retry bounds THIS machine is allowed to spend, decided once from the settings file's
    /// declared machine profile. Held here rather than looked up at the point of use so a run
    /// cannot be censused under one policy and retried under another.
    /// </summary>
    private static TripwireRetryPolicy _policy = TripwireRetryPolicy.None;

    /// <summary>
    /// One COM session held for the whole live tier. The census itself opens and releases
    /// short-lived Outlook references; if the tests STARTED Outlook, releasing the last one
    /// arms its idle self-exit (~11.5 min - the measured headless lifetime), which then
    /// fires in the middle of the run and turns every later COM call into "RPC server is
    /// unavailable". Holding one reference keeps the instance alive exactly like a real
    /// agent session does. Released in <see cref="Verify"/> - never quits Outlook (S7).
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
    /// The store the census EXEMPTS as the hub, or the empty string when it exempts none. The hub is
    /// exempt only where the suite may write in it: its churn is tagged and swept there. On a read-only
    /// machine (<see cref="LiveWriteAccess.RefusesEveryWrite"/>) nothing may be written anywhere, so the
    /// hub is censused item by item and compared like every other store - a departure from it FAILS and
    /// an arrival is noted - and <see cref="TripwireWatchSoundness"/> counts it as a store the census can
    /// fail on. Decided 2026-10-03 for the Exchange VM (Q108), whose one mailbox is real mail AND its hub.
    /// </summary>
    public static string ExemptHub(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return settings.RefusesEveryWrite ? string.Empty : settings.TestHubStoreDisplayName;
    }

    /// <summary>
    /// The watched stores besides the hub in which a test may write contacts (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>):
    /// the census exempts their contacts and calendars as it does the hub's, and nothing else of them.
    /// </summary>
    public static IReadOnlyList<string> TestContactStores(LiveTestSettings settings)
    {
        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
        return WatchedStores(settings).Where(s => !allowlist.IsHub(s) && allowlist.HoldsTestContacts(s)).ToList();
    }

    /// <summary>
    /// Stores the tripwire watches: every configured primary, every delegate store, and every
    /// declared BYSTANDER.
    /// <para>
    /// The bystanders are unioned in rather than assumed to be among the primaries, so the
    /// declaration is sufficient on its own: a store named there is watched whether or not
    /// whoever wrote the settings also remembered to list it above. The runbook does list it,
    /// which is why this normally adds nothing - but "normally" is not what the guard rests on,
    /// and <see cref="TripwireWatchSoundness"/> refuses the run if a declared bystander ever
    /// falls out of this list.
    /// </para>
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
    /// Takes the baseline once per process. Throws (refusing the live tier) when any
    /// watched store cannot be censused.
    /// </summary>
    public static void EnsureBaseline(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        lock (Gate)
        {
            // Whether this census is entitled to conclude anything at all, before the machine
            // is asked about and before every COM call. A store the tripwire watches that the
            // suite may nevertheless write to makes "nothing but the suite changes a mailbox
            // here" false exactly where the guard depends on it being true, so a contradiction
            // between the watched set, the write allowlist and the bystander declaration
            // refuses the tier instead of silently weakening it.
            //
            // It refuses the OTHER unusable shape here too: a configuration with no watched
            // store the census could fail on - one PST that is also the hub, or a hub plus
            // stores the identity grant still opens up. That used to warn and proceed. It
            // refuses now, because such a run prints "0 failure(s)" by construction and that
            // line then goes in a report as though it had been earned.
            //
            // FIRST, ahead of the health gate, for two reasons. A settings file that
            // contradicts itself is wrong whatever Outlook is doing, and it is the one of the
            // two the maintainer can fix. And with nothing touching COM ahead of it, this line
            // is reachable from CI: a T1 test hands EnsureBaseline a contradictory settings
            // object and sees the refusal on a runner that has no Outlook and no settings file
            // - which is why the allowlist here is BUILT from the settings passed in rather
            // than read off the machine.
            TripwireWatchReport watch = TripwireWatchSoundness.Require(
                WatchedStores(settings), LiveStoreWriteGuard.Build(settings), settings.BystanderStoreDisplayNames);

            // Health gate next, ahead of the early return and ahead of every COM call.
            // This method is the single funnel all eight live collection fixtures pass
            // through, and the OutlookComSession.Connect below is the exact line that sat
            // for 10 and then 15 minutes against a wedged Outlook on 2026-08-18. Asked per
            // collection rather than once per process because the probe costs microseconds
            // and Outlook can wedge mid-suite as easily as before it.
            LiveOutlookPreflight.Require();

            // The two machine guards that need no COM, armed HERE because this is the one
            // funnel every guarded collection passes (2026-10-03, first guest live run). They
            // used to be armed only by LivePhase1Fixture, so a run selecting no Phase-1 test -
            // the unindexed guest's whole filter, since every Phase-1 test needs the index -
            // never probed its sink, never checked its corpus, and never switched on the
            // arrival waits' delivery nudge: three self-sent seeds then sat in the sink while
            // their tests timed out, because one SendAndReceive had fetched before the
            // submission landed and nothing asked again. Both are once per process, so a
            // second fixture pays nothing.
            LiveCorpusFreshness.EnsureFresh(settings);
            LiveMailSink.EnsureReachable(settings);

            // Stream K2, question 9 (a): the settings the end of each collection sweeps with, and every OUTLOOK.EXE running
            // now watched, so that one which ends unexpectedly is seen at the collection's end.
            _settings ??= settings;
            LiveOutlookCrashWatch.Observe();

            if (_baseline != null)
            {
                return;
            }

            // The Exchange VM's test account (2026-10-08): a run there writes in a real mailbox no checkpoint
            // restores, so it must carry the run marker the host recorded; its hub must hold no tagged item of
            // an unrecorded run; and what the read-only stores already held is noted, so that the sweep judges
            // what THIS run did. All of it reads; every other machine returns at once.
            LiveRunMarker.RequireRecordedOnExchange(settings);
            LiveArtifactSweep.CheckHubBeforeTheRun(settings, line => Console.WriteLine(line));
            LiveArtifactBaseline.Capture(settings, line => Console.WriteLine(line));

            _hub = ExemptHub(settings);
            _lazyHierarchyStores = settings.ExpectedDelegateStoreDisplayNames.ToList();
            _testContactStores = TestContactStores(settings);

            // The retry bounds come from what the machine DECLARES itself to be, and from
            // whether this process is itself somebody's bounded re-run. Both rungs of the
            // ladder exist to separate the suite from a person, a rule, a retention policy or
            // an Exchange sync; a machine that has none of those gets none of the bounds, and
            // its first reading is the verdict.
            _policy = TripwireRetryPolicy.For(settings.MachineProfile, TripwireReRunDriver.IsReRunChild);

            // Printed before the first COM call: a run that turns out to have been pointed
            // at the wrong machine's settings should say so at the top of the log, not be
            // inferred afterwards from which tests behaved oddly.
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

            // Mail left queued by an earlier run is indistinguishable, at teardown, from mail
            // this run failed to clean up - so the Outbox is asked about at the first moment COM
            // is available, which is here, before any collection has sent anything. It used to be
            // asked by LivePhase1Fixture's session, i.e. only on a run that selected a Phase-1
            // test, and then only when that collection's turn came - after the alphabetically
            // earlier collections had already sent mail of their own.
            // The Outlook the keep-alive session may just have started is watched as well.
            LiveOutlookCrashWatch.Observe();
            try
            {
                LiveMailSink.EnsureOutboxDrained(_keepAlive!, settings);

                // The Exchange VM (2026-11-17): the test mailbox by IDENTITY before the census counts anything.
                // Its profile holds that mailbox twice - its own cached store and an online entry automapped
                // through the bystander's Full Access - and this refuses the tier unless the hub's name is the
                // test account's own store, no watched store or bystander is the same mailbox under another entry,
                // and no two watched stores are one mailbox. Every other machine returns at once.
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
    /// Signals that one guarded collection has finished, and verifies the run when nothing
    /// guarded comes after it.
    /// <para>
    /// Every live collection fixture calls this from its dispose, because which collection
    /// ends the run is a property of the FILTER, not of the suite. A run selecting one test
    /// class ends at that class's collection; a whole-tier run ends at
    /// <see cref="LiveCollections.Lifecycle"/>, which the collection orderer forces last.
    /// Before this existed only the second case was verified, so every filtered run - which
    /// is how the tier is used on a test machine - paid for a baseline and threw it away.
    /// </para>
    /// <para>
    /// When the run plan is <see cref="GuardedCollectionPosition.Unknown"/> (nothing
    /// published, so the collection orderer did not run) this verifies and stays ARMED, so
    /// each later collection boundary is checked too. That costs a census per collection and
    /// is the deliberate trade: an unverified run is the only outcome that must not happen.
    /// </para>
    /// <para>
    /// <b>The sweep first</b> (stream K2, question 9 (a), decided by the coordinator on 2026-12-16): at every collection's
    /// end, after an OUTLOOK.EXE ended unexpectedly, the run's items are swept, Outlook is restarted
    /// and they are swept again; and at the run's last collection they are swept whatever happened
    /// (<see cref="LiveArtifactSweep.AtCollectionEnd"/>). The census still runs when the sweep refused, and both refusals
    /// are thrown together.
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
    /// Re-censuses and compares. Throws naming the store, the folder, the items and where
    /// they went when anything was removed outside the hub, and ends with an attribution
    /// line saying how far the evidence actually goes. Runs once; later calls are no-ops.
    /// <para>
    /// A suspected loss is not reported straight away: it goes through
    /// <see cref="TripwireRetryLadder"/> under this machine's <see cref="TripwireRetryPolicy"/>
    /// - 2 re-censuses and, since Q74 A1, NO re-run on the read-only Production profile (the
    /// out-of-process re-run would start a live run that writes), and NOTHING on any other, where
    /// the post-run census is the verdict - and whatever it did is reported in both directions: a
    /// run that passed on the second census says so, in the same summary line a clean run uses.
    /// </para>
    /// <para>
    /// A delta that SURVIVED a re-census and then cleared reports
    /// <see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>: a pass for the reader, and a
    /// throw all the same, so the process cannot exit zero on the one shape where a real loss
    /// of mail could otherwise end as a green run.
    /// </para>
    public static void Verify()
    {
        Verify(final: true);
    }

    /// <summary>
    /// The comparison, with <paramref name="final"/> saying whether this is the last word on
    /// the run. A final verification latches (later calls are no-ops) and releases the
    /// keep-alive COM reference; a non-final one does neither, so the baseline survives to be
    /// compared again at the next collection boundary.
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

        // The confirmed removals this process made (Q138) - empty on every run but the one that removed one.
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
            // Confirm before crying, but BOUNDED and on the record: every retry is a chance
            // to convert a real loss into a pass, so the ladder stops the moment two censuses
            // agree, and whatever it did is printed whether it ends in a pass or a failure.
            // TripwireRetryLadder owns the rules; this supplies the censuses and the bounds
            // this machine is entitled to.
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

        // Releases COM references only - Outlook keeps running (S7: never kill/close). Held
        // on a non-final pass: releasing the last reference to an Outlook the tests started
        // arms its idle self-exit, and the run is not over yet.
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

        // Told to the process that started this one, if any, BEFORE the refusal: a parent
        // driving the bounded re-run rung reads this to tell "the delta came back" from "some
        // other test failed", and only the first of those earns the sentence about the suite
        // removing mail. Getting this backwards would cost accuracy and nothing else - every
        // marker a parent cannot trust maps to Inconclusive, which fails.
        TripwireReRunDriver.RecordOwnVerdict(TripwireRunVerdict.RefusalFor(verdict, retry) != null);

        // The whole decision AND the throw, in one call, because this method is behind a COM
        // census that no CI test can execute: an `if` here is a condition a mutation can invert
        // where nothing would notice, and that was measured rather than supposed. Enforce
        // consults the RETRY REPORT as well as the rebuilt verdict, which is what makes PASSED
        // WITH A SURVIVED DELTA fail - the ladder confirmed nothing, and a delta that was real
        // at two separate readings still must not leave a green run behind it.
        TripwireRunVerdict.Enforce(verdict, retry);
    }

    /// <summary>
    /// The live half of <see cref="TripwireRetryLadder"/>: real censuses, a real wait, and an
    /// honest refusal to pretend it can drive the re-run rung.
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
        /// Blocks the teardown for the gap. Deliberate: the alternative is comparing two
        /// censuses taken in the same instant, which would confirm every transient reading
        /// it was supposed to filter out.
        /// </summary>
        public void Wait(TimeSpan gap)
        {
            Console.WriteLine(
                "[tripwire] waiting " + gap.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                + " s before the next census.");
            Thread.Sleep(gap);
        }

        /// <summary>
        /// One more census against the SAME baseline. Throws exactly as the first pass does
        /// when a store cannot be censused, which refuses the run rather than clearing it.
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
        /// The guarded collections this run actually executed, which is as far as the evidence
        /// goes. A before/after census cannot name an actor at all (that is why the attribution
        /// line says so), and the write allowlist confines the suite to the hub, so a failure
        /// OUTSIDE the hub points at no collection in particular - only at this run. On a
        /// filtered run that is already a short list, which is the whole reason it is worth
        /// naming rather than saying "the tier".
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
        /// Performed OUT OF PROCESS, which is the only thing that makes it safe.
        /// <para>
        /// Running it in this process would mean starting a second xunit run of this assembly
        /// from inside the first one's teardown: it would re-enter the fixtures that are
        /// currently disposing, re-take a baseline over a profile mid-teardown, and write to a
        /// mailbox at the moment when nothing is left to sweep the artifacts away. A child
        /// process shares none of that - it is an ordinary, fully guarded live run with its own
        /// preflight, census, allowlist, sweep and verification, which is exactly the run this
        /// rung used to print instructions for.
        /// </para>
        /// <para>
        /// The decision is <see cref="TripwireReRunDriver"/>'s; this only names the selections.
        /// Every way the child can fail to answer is
        /// <see cref="TripwireReRunOutcome.Inconclusive"/>, which fails the run.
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
    /// Test hook: forgets the baseline AND the run plan so a self-test can drive the guard.
    /// The two are reset together because a plan left over from one case would decide
    /// whether the next one verifies.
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
    /// One census over every watched store, plus how much of it was walked item by item.
    /// <para>
    /// <paramref name="repeatOf"/> is null for the baseline and the baseline census for every
    /// later pass: a folder identified at one end and only counted at the other cannot be
    /// compared item by item, so later passes repeat the baseline's choices instead of
    /// re-deciding them against a budget that has since moved.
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
                // The plan doubles as the census's progress record, and it is the only thing
                // still readable when the STA call TIMED OUT rather than failed - the census
                // thread may even still be running. Without it a timeout says which store
                // was too slow and nothing about WHY, which is exactly the position the
                // 2026-08-20 refusal left the maintainer in: no way to tell a slow folder
                // tree from a slow item walk. A count here may be a moment stale; it is a
                // diagnostic, and nothing decides anything from it.
                throw new InvalidOperationException(
                    "REFUSING to run the live tier: the " + phase + " per-store census for '" + store
                    + "' could not be taken (" + ex.GetType().Name + ": " + ex.Message
                    + ") after " + storeClock.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture)
                    + " ms, having reached " + plan.Describe()
                    + ". An unmeasured mailbox cannot be proven untouched.",
                    ex);
            }

            storeClock.Stop();

            // Per store, not just per pass: a profile where ONE mailbox costs minutes and
            // the other four cost milliseconds is invisible in a single total, and that is
            // the shape this census actually has on an Exchange profile with delegate
            // mailboxes that may not be cached locally.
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
    /// How much of one store to walk. The hub is counted only - this guard exempts it
    /// anyway, its churn is tagged, and it is the busiest store in the run.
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

    /// <summary>One census and what identifying it cost, so a run reports its own overhead.</summary>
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
