// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What a second run of the collections that ran says about a loss.</summary>
public enum TripwireReRunOutcome
{
    /// <summary>It gave no answer. The zero value, so that a source that says nothing fails the run.</summary>
    Inconclusive = 0,

    /// <summary>They ran again and the loss did not come back.</summary>
    NotReproduced = 1,

    /// <summary>The loss came back, so the tests cause it and not a person who uses the mailbox.</summary>
    Reproduced = 2,
}

/// <summary>
/// What the steps of the ladder mean for the run. Two of the three read as a pass, and only one of them lets the run pass.
/// </summary>
public enum TripwireRunOutcome
{
    /// <summary>Nothing was suspected, or the loss was gone at the first further count. Only this lets the run pass.</summary>
    Passed = 0,

    /// <summary>
    /// The loss was still there at a further count, so the items were gone at two counts, and then it cleared: at a later
    /// count, or because a second run did not bring it back. It reads as a pass and fails the run all the same, because
    /// otherwise a real loss of mail could end as a run that passed.
    /// </summary>
    PassedWithASurvivedDelta = 1,

    /// <summary>The loss was still there after everything the ladder may do.</summary>
    Failed = 2,
}

/// <summary>
/// How far the ladder may go on one machine. The rules are the ladder's own and the same everywhere; only these numbers differ.
/// <para>
/// A further count asks whether the mailbox came to rest, and a second run asks whether it was the tests or a person. Both make
/// sense only where something else than the tests changes a mailbox. On the two offline test machines nothing does: the
/// mailboxes are data files, nobody is at the keyboard, and mail goes only to a sink on the machine itself. So the first count
/// is the verdict there.
/// </para>
/// <para>
/// A profile this does not know gets nothing either, because every further look is a chance to take a real loss for none.
/// </para>
/// <para>
/// The machines with real mailboxes get the further counts, which only read, and never the second run: that is another live
/// run, of every class of every collection that ran, some of which write, and its best outcome still fails the run.
/// </para>
/// </summary>
public sealed class TripwireRetryPolicy
{
    private TripwireRetryPolicy(string name, int maxReCensuses, int reCensusGapSeconds, int maxImplicatedReRuns)
    {
        if (maxReCensuses < 0 || reCensusGapSeconds < 0 || maxImplicatedReRuns < 0)
        {
            throw new ArgumentException("A retry policy cannot spend a negative number of anything.", nameof(name));
        }

        Name = name;
        MaxReCensuses = maxReCensuses;
        ReCensusGapSeconds = reCensusGapSeconds;
        MaxImplicatedReRuns = maxImplicatedReRuns;
    }

    /// <summary>
    /// The whole ladder: two further counts about 30 s apart, and then one second run. No machine profile gets it.
    /// </summary>
    public static TripwireRetryPolicy Production { get; } = new(
        "Production",
        TripwireRetryLadder.MaxReCensuses,
        TripwireRetryLadder.ReCensusGapSeconds,
        TripwireRetryLadder.MaxImplicatedReRuns);

    /// <summary>
    /// For the maintainer's workstation, where nothing may be written: two further counts about 30 s apart, and no second run.
    /// A loss that is still there after both fails the run.
    /// </summary>
    public static TripwireRetryPolicy ReadOnlyProduction { get; } = new(
        "Production, read-only machine (re-censuses only - a re-run would start a live run that writes)",
        TripwireRetryLadder.MaxReCensuses,
        TripwireRetryLadder.ReCensusGapSeconds,
        0);

    /// <summary>
    /// For the Exchange VM: two further counts about 30 s apart, because the real mailbox there changes by itself - it syncs,
    /// has rules on the server and a retention policy, mail arrives, and its owner may be at work in it on another device - and
    /// never a second run, which would be another live run on it. That holds whether the VM may write or not.
    /// </summary>
    public static TripwireRetryPolicy ExchangeGuest { get; } = new(
        "ExchangeGuest (re-censuses only - a real Exchange mailbox syncs and has an owner; a re-run would start a second live run on it)",
        TripwireRetryLadder.MaxReCensuses,
        TripwireRetryLadder.ReCensusGapSeconds,
        0);

    /// <summary>
    /// No further look: the count after the run is the verdict. For a machine on which only the tests change a mailbox, and for
    /// one that declares no profile this knows.
    /// </summary>
    public static TripwireRetryPolicy None { get; } = new("None", 0, 0, 0);

    /// <summary>Its name in the run's output.</summary>
    public string Name { get; }

    /// <summary>How many further counts a suspected loss gets at most.</summary>
    public int MaxReCensuses { get; }

    /// <summary>The seconds between two counts.</summary>
    public int ReCensusGapSeconds { get; }

    /// <summary>How often the collections that ran may run again.</summary>
    public int MaxImplicatedReRuns { get; }

    /// <summary>The time between two counts.</summary>
    public TimeSpan ReCensusGap => TimeSpan.FromSeconds(ReCensusGapSeconds);

    /// <summary>True when a suspected loss gets any further look at all.</summary>
    public bool RetriesAtAll => MaxReCensuses > 0 || MaxImplicatedReRuns > 0;

    /// <summary>
    /// The bounds for a machine: those of the Exchange VM for its two profiles, <see cref="ReadOnlyProduction"/> for a
    /// Production profile, because nothing may be written there (<see cref="LiveWriteAccess.RefusesEveryWrite"/>), and
    /// <see cref="None"/> for <see cref="LiveMachineProfile.Portable"/> and for a value this does not know.
    /// </summary>
    public static TripwireRetryPolicy For(LiveMachineProfile profile)
    {
        // With the test account the VM still has the real mailbox beside it, which syncs and has an owner.
        if (profile == LiveMachineProfile.ExchangeGuest || profile == LiveMachineProfile.ExchangeTestAccount)
        {
            return ExchangeGuest;
        }

        if (profile != LiveMachineProfile.Production)
        {
            return None;
        }

        return LiveWriteAccess.RefusesEveryWrite(profile) ? ReadOnlyProduction : Production;
    }

    /// <summary>
    /// The same for a process that may itself be a second run. That one gets no second run of its own, or each would start the
    /// next. It keeps its counts, so that it does not report a passing change as a loss.
    /// </summary>
    public static TripwireRetryPolicy For(LiveMachineProfile profile, bool isReRunChild)
    {
        TripwireRetryPolicy policy = For(profile);
        return isReRunChild ? policy.WithoutReRuns() : policy;
    }

    /// <summary>The same counts, and no second run.</summary>
    public TripwireRetryPolicy WithoutReRuns()
    {
        return MaxImplicatedReRuns == 0
            ? this
            : new TripwireRetryPolicy(Name + " (re-run child)", MaxReCensuses, ReCensusGapSeconds, 0);
    }

    /// <summary>One line for the run's output that says which bounds it got.</summary>
    public string Describe()
    {
        return RetriesAtAll
            ? "policy " + Name + ": at most " + MaxReCensuses + " re-census(es) ~" + ReCensusGapSeconds
                + " s apart, then at most " + MaxImplicatedReRuns + " bounded re-run(s)"
            : "policy " + Name + ": NO RETRIES - the post-run census is the verdict";
    }
}

/// <summary>What the ladder needs from outside, so that T1 can test every branch without Outlook, a mailbox or waiting.</summary>
public interface ITripwireRetrySource
{
    /// <summary>Waits between two counts. A test does not have to.</summary>
    void Wait(TimeSpan gap);

    /// <summary>
    /// One more count of every watched store, compared with the same first one; numbered from 1. It may throw: a count that
    /// cannot be made has to refuse the run, and not clear a loss.
    /// </summary>
    TripwireVerdict ReCensus(int attempt);

    /// <summary>
    /// Which collections could have caused <paramref name="persisting"/>. None means that nothing can run again, and that fails
    /// the run.
    /// </summary>
    IReadOnlyList<string> ImplicatedBy(IReadOnlyList<TripwireFailure> persisting);

    /// <summary>Runs exactly those again and says whether the loss came back.</summary>
    TripwireReRunOutcome ReRun(IReadOnlyList<string> implicated, int attempt);
}

/// <summary>
/// The record of what <see cref="TripwireRetryLadder"/> did with a loss: the verdict, how many looks it took, and what changed
/// between them. Every further look is a chance to take a real loss for none, so a run that passed at the second count must not
/// read like one that passed at the first.
/// </summary>
public sealed class TripwireRetryReport
{
    private TripwireRetryReport(
        bool entered,
        TripwireRunOutcome outcome,
        IReadOnlyList<TripwireFailure> confirmed,
        int reCensuses,
        int reRuns,
        bool survivedARecensus,
        bool boundReached,
        IReadOnlyList<string> steps)
    {
        // The tripwire throws on Failed, and Failed follows from Outcome. So with these two checks no report can say that a loss
        // was seen at two counts and let the run pass, whoever makes it.
        if (survivedARecensus && outcome == TripwireRunOutcome.Passed)
        {
            throw new ArgumentException(
                "A tripwire retry report cannot say a suspected loss SURVIVED a re-census and also report a "
                + "clean pass. A delta seen at two separate readings is real, and the one shape in this design "
                + "where real mail loss could end as a green run is exactly this one. Use "
                + nameof(TripwireRunOutcome.PassedWithASurvivedDelta) + ", which reads as a pass and still "
                + "fails the run.",
                nameof(outcome));
        }

        if (!survivedARecensus && outcome == TripwireRunOutcome.PassedWithASurvivedDelta)
        {
            throw new ArgumentException(
                "A tripwire retry report cannot claim a survived delta when nothing survived a re-census. "
                + "The headline would tell a reader to go looking for items that were never missing twice.",
                nameof(outcome));
        }

        Entered = entered;
        Outcome = outcome;
        Confirmed = confirmed;
        ReCensuses = reCensuses;
        ReRuns = reRuns;
        SurvivedARecensus = survivedARecensus;
        BoundReached = boundReached;
        Steps = steps;
    }

    /// <summary>False when nothing was suspected, so the ladder had nothing to do.</summary>
    public bool Entered { get; }

    /// <summary>What it means for the run.</summary>
    public TripwireRunOutcome Outcome { get; }

    /// <summary>
    /// True when the run must fail. It follows from <see cref="Outcome"/>, and everything but
    /// <see cref="TripwireRunOutcome.Passed"/> fails, so an outcome that is added later fails too until somebody decides
    /// otherwise.
    /// </summary>
    public bool Failed => Outcome != TripwireRunOutcome.Passed;

    /// <summary>The losses that were still there at the end. Empty on a pass.</summary>
    public IReadOnlyList<TripwireFailure> Confirmed { get; }

    /// <summary>How many further counts were made, at most <see cref="TripwireRetryLadder.MaxReCensuses"/>.</summary>
    public int ReCensuses { get; }

    /// <summary>How many second runs were made, at most <see cref="TripwireRetryLadder.MaxImplicatedReRuns"/>.</summary>
    public int ReRuns { get; }

    /// <summary>
    /// True when a loss was still there at a further count. From then on it counts as real, whatever the verdict becomes.
    /// </summary>
    public bool SurvivedARecensus { get; }

    /// <summary>True when the ladder went as far as it may, and did not stop early.</summary>
    public bool BoundReached { get; }

    /// <summary>Step by step: what was suspected, what stayed, what cleared and what was new.</summary>
    public IReadOnlyList<string> Steps { get; }

    /// <summary>The line a reader sees first.</summary>
    public string Headline
    {
        get
        {
            if (!Entered)
            {
                return "[tripwire] no retry: the post-run census found nothing to confirm.";
            }

            if (Outcome == TripwireRunOutcome.Failed)
            {
                return "[tripwire] RETRIED AND STILL FAILING: a suspected loss survived "
                    + Plural(ReCensuses, "re-census", "re-censuses") + " and "
                    + Plural(ReRuns, "re-run", "re-runs") + ".";
            }

            return Outcome == TripwireRunOutcome.PassedWithASurvivedDelta
                ? "[tripwire] " + SurvivedDeltaHeadline + ": a suspected loss survived at least one re-census "
                    + "before it cleared, so the items really were gone at two separate readings. The retry "
                    + "ladder's verdict is a PASS and THE RUN STILL EXITS NON-ZERO - a delta that survived a "
                    + "reading is the one shape in this design where real mail loss could end as a green run. "
                    + "Read the attempts below; the items named there are still worth a look."
                : "[tripwire] RETRIED AND PASSED: the suspected loss was not reproducible on a second census.";
        }
    }

    /// <summary>
    /// The words for <see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>, the same wherever they are printed.
    /// </summary>
    public const string SurvivedDeltaHeadline = "PASSED WITH A SURVIVED DELTA";

    /// <summary>One line for the run's summary, so that a run that looked again never reads like one that did not.</summary>
    public string Summary
    {
        get
        {
            if (!Entered)
            {
                return "retry: none needed";
            }

            return "retry: " + Count(ReCensuses) + " re-census(es), " + Count(ReRuns) + " re-run(s), verdict "
                + Outcome switch
                {
                    TripwireRunOutcome.Failed => "FAILED",
                    TripwireRunOutcome.PassedWithASurvivedDelta => SurvivedDeltaHeadline + " (fails the run)",
                    _ => "PASSED",
                };
        }
    }

    /// <summary>The count after the run found nothing, so no further look was needed.</summary>
    public static TripwireRetryReport NotNeeded()
    {
        return new TripwireRetryReport(
            entered: false,
            outcome: TripwireRunOutcome.Passed,
            confirmed: Array.Empty<TripwireFailure>(),
            reCensuses: 0,
            reRuns: 0,
            survivedARecensus: false,
            boundReached: false,
            steps: Array.Empty<string>());
    }

    /// <summary>The whole record: the first line, then every step on a line.</summary>
    public string Describe()
    {
        return Entered
            ? Headline + Environment.NewLine + string.Join(Environment.NewLine, Steps.Select(step => "  " + step))
            : Headline;
    }

    /// <summary>
    /// The ladder ended without a confirmed loss. Whether the run passes follows from <paramref name="survivedARecensus"/> and
    /// is no parameter of its own, so that the two cannot differ.
    /// </summary>
    internal static TripwireRetryReport Cleared(
        int reCensuses, int reRuns, bool survivedARecensus, bool boundReached, IReadOnlyList<string> steps)
    {
        return new TripwireRetryReport(
            entered: true,
            outcome: survivedARecensus
                ? TripwireRunOutcome.PassedWithASurvivedDelta
                : TripwireRunOutcome.Passed,
            confirmed: Array.Empty<TripwireFailure>(),
            reCensuses,
            reRuns,
            survivedARecensus,
            boundReached,
            steps);
    }

    internal static TripwireRetryReport Confirms(
        IReadOnlyList<TripwireFailure> confirmed,
        int reCensuses,
        int reRuns,
        bool survivedARecensus,
        bool boundReached,
        IReadOnlyList<string> steps)
    {
        return new TripwireRetryReport(
            entered: true,
            outcome: TripwireRunOutcome.Failed,
            confirmed,
            reCensuses,
            reRuns,
            survivedARecensus,
            boundReached,
            steps);
    }

    private static string Plural(int value, string one, string many)
    {
        return Count(value) + " " + (value == 1 ? one : many);
    }

    private static string Count(int value)
    {
        return value.ToString(CultureInfo.InvariantCulture);
    }
}

/// <summary>
/// Decides whether a live run may end quietly, and what it says when it may not. <c>LiveStoreCountTripwire.Verify</c> needs
/// Outlook, so T1 cannot run it; the decision stands here, where T1 tests it, and T1 also reads in the compiled method that it
/// is called.
/// </summary>
public static class TripwireRunVerdict
{
    /// <summary>
    /// The message to refuse the run with, or null when it may end quietly. Both are asked: a loss that was there at two counts
    /// and then cleared (<see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>) fails the run although the verdict names
    /// none.
    /// </summary>
    public static string? RefusalFor(TripwireVerdict verdict, TripwireRetryReport retry)
    {
        ArgumentNullException.ThrowIfNull(verdict);
        ArgumentNullException.ThrowIfNull(retry);
        if (!verdict.Failed && !retry.Failed)
        {
            return null;
        }

        return verdict.Failed
            ? verdict.Describe() + Environment.NewLine + retry.Describe()
            : retry.Describe();
    }

    /// <summary>
    /// Throws when the run is refused. The decision and the throw are one call, so that <c>LiveStoreCountTripwire.Verify</c>
    /// has no condition of its own: one that is turned round there would fail no test.
    /// </summary>
    public static void Enforce(TripwireVerdict verdict, TripwireRetryReport retry)
    {
        string? refusal = RefusalFor(verdict, retry);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }
}

/// <summary>
/// What the tripwire does with a suspected loss. It looks again a fixed number of times, so that a misreading does not fail the
/// run, and a real loss cannot be looked at until it passes.
/// <para>
/// <b>Two questions.</b> Is the loss real? A further count answers that: Outlook does not always list a folder the same way
/// while it is busy, and a loss that is gone when the same first count is compared again was a misreading. Did the tests do it?
/// A second run of the same tests answers that: a person who files their own mail does it once, and a test that deletes
/// something does it again.
/// </para>
/// <para>
/// <b>The steps.</b> The count after the run fails; then up to <see cref="MaxReCensuses"/> further counts,
/// <see cref="ReCensusGapSeconds"/> s apart, each keeping only the losses that are still there by
/// <see cref="TripwireFailure.Key"/>; if any is left, at most <see cref="MaxImplicatedReRuns"/> second run; and if that does
/// not clear it, the run fails. It stops as soon as nothing is left, and every step is in
/// <see cref="TripwireRetryReport.Steps"/>. A count of a whole profile took 16.9 s for 5 stores, about 160 folders and 2,000
/// items, against 27 minutes for the live tier.
/// </para>
/// <para>
/// <b>A loss that was still there at a further count never lets the run pass</b>, also when it clears later
/// (<see cref="TripwireRunOutcome.PassedWithASurvivedDelta"/>). <see cref="TripwireRetryReport"/> cannot be made to say otherwise.
/// </para>
/// <para>
/// How many steps a machine gets is up to <see cref="TripwireRetryPolicy"/>; the rules here are the same for all of them.
/// </para>
/// </summary>
public static class TripwireRetryLadder
{
    /// <summary>
    /// How many further counts a suspected loss gets at most. Two: a third would say nothing new, and would be one more chance
    /// to pass by accident.
    /// </summary>
    public const int MaxReCensuses = 2;

    /// <summary>
    /// The seconds between two counts: long enough for a move, a sync or a rule to finish, and little against the 27 minutes of
    /// the live tier.
    /// </summary>
    public const int ReCensusGapSeconds = 30;

    /// <summary>How often the collections that ran may run again. Once: trying until the answer pleases proves nothing.</summary>
    public const int MaxImplicatedReRuns = 1;

    /// <summary>The time between two counts.</summary>
    public static TimeSpan ReCensusGap => TimeSpan.FromSeconds(ReCensusGapSeconds);

    /// <summary>
    /// Takes the steps for one suspected loss and returns the verdict with everything it did, with the bounds of the whole
    /// ladder.
    /// </summary>
    /// <param name="suspected">The comparison after the run that failed. One that did not is refused.</param>
    /// <param name="source">Where the further counts and the second run come from.</param>
    public static TripwireRetryReport Resolve(TripwireVerdict suspected, ITripwireRetrySource source)
    {
        return Resolve(suspected, source, TripwireRetryPolicy.Production);
    }

    /// <summary>The same with the bounds of a machine. With none, the count after the run is the verdict.</summary>
    /// <param name="suspected">The comparison after the run that failed. One that did not is refused.</param>
    /// <param name="source">Where the further counts and the second run come from.</param>
    /// <param name="policy">How far the ladder may go on this machine.</param>
    public static TripwireRetryReport Resolve(
        TripwireVerdict suspected, ITripwireRetrySource source, TripwireRetryPolicy policy)
    {
        ArgumentNullException.ThrowIfNull(suspected);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(policy);
        if (!suspected.Failed)
        {
            throw new ArgumentException(
                "The retry ladder is only entered on a suspected loss. Re-censusing a clean verdict would spend "
                + "the bounds on nothing and could only ever turn a pass into a failure.",
                nameof(suspected));
        }

        List<TripwireFailure> survivors = Distinct(suspected.FailureRecords);
        HashSet<string> everSeen = new(survivors.Select(f => f.Key), StringComparer.Ordinal);
        List<string> steps = new()
        {
            "post-run census: " + Count(survivors.Count) + " suspected failure(s) - " + Keys(survivors) + ". "
                + policy.Describe() + ".",
        };

        int reCensuses = 0;
        bool survivedARecensus = false;
        while (survivors.Count > 0 && reCensuses < policy.MaxReCensuses)
        {
            source.Wait(policy.ReCensusGap);
            reCensuses++;
            TripwireVerdict again = source.ReCensus(reCensuses);
            HashSet<string> nowKeys = new(again.FailureRecords.Select(f => f.Key), StringComparer.Ordinal);
            List<TripwireFailure> persisted = survivors.Where(f => nowKeys.Contains(f.Key)).ToList();
            List<TripwireFailure> cleared = survivors.Where(f => !nowKeys.Contains(f.Key)).ToList();
            List<string> appeared = new();
            foreach (TripwireFailure failure in again.FailureRecords)
            {
                if (everSeen.Add(failure.Key))
                {
                    appeared.Add(failure.Key);
                }
            }

            steps.Add(
                "re-census " + Count(reCensuses) + " of " + Count(policy.MaxReCensuses) + " (~"
                + Count(policy.ReCensusGapSeconds) + " s later): "
                + (persisted.Count > 0 ? "PERSISTED " : "persisted ") + Count(persisted.Count) + " of "
                + Count(survivors.Count) + "; cleared: " + (cleared.Count == 0 ? "none" : Keys(cleared))
                + "; new since the post-run census: "
                + (appeared.Count == 0 ? "none" : string.Join(", ", appeared)) + ".");

            survivors = persisted;
            survivedARecensus = survivedARecensus || survivors.Count > 0;
        }

        if (survivors.Count == 0)
        {
            steps.Add(
                "two censuses agree: nothing that failed the post-run census was still failing "
                + Count(reCensuses) + " reading(s) later, so this was enumeration noise and the run passes.");
            return TripwireRetryReport.Cleared(
                reCensuses, reRuns: 0, survivedARecensus, boundReached: false, steps);
        }

        steps.Add(
            policy.MaxReCensuses == 0
                ? "NO RE-CENSUS IS CONFIGURED on this machine profile (" + policy.Name + "), so the post-run "
                    + "census is the verdict: " + Count(survivors.Count) + " failure(s) - " + Keys(survivors)
                    + ". Nothing but the suite changes a mailbox here, so a count change outside the hub is a "
                    + "fault by definition and there is no second reading that could make it not one."
                : "BOUND REACHED: all " + Count(policy.MaxReCensuses) + " re-census(es) are spent and "
                    + Count(survivors.Count) + " failure(s) survived every one - " + Keys(survivors)
                    + ". Escalating to a bounded re-run; this is an escalation, not a give-up.");

        if (policy.MaxImplicatedReRuns == 0)
        {
            // Before ImplicatedBy is asked: without a second run its answer is of no use, and from here every way fails the run.
            steps.Add(
                "no re-run is permitted under this policy, and an experiment nobody performed exonerates "
                + "nothing - FAILING.");
            return TripwireRetryReport.Confirms(
                survivors, reCensuses, reRuns: 0, survivedARecensus, boundReached: true, steps);
        }

        IReadOnlyList<string> implicated = source.ImplicatedBy(survivors);
        if (implicated.Count == 0)
        {
            steps.Add(
                "no test could be named as plausibly implicated, so there is nothing to re-run and nothing that "
                + "could exonerate the delta - FAILING.");
            return TripwireRetryReport.Confirms(
                survivors, reCensuses, reRuns: 0, survivedARecensus, boundReached: true, steps);
        }

        int reRuns = 0;
        TripwireReRunOutcome outcome = TripwireReRunOutcome.Inconclusive;
        while (reRuns < policy.MaxImplicatedReRuns)
        {
            reRuns++;
            outcome = source.ReRun(implicated, reRuns);
            steps.Add(
                "re-run " + Count(reRuns) + " of " + Count(policy.MaxImplicatedReRuns) + " over "
                + Count(implicated.Count) + " implicated selection(s) (" + string.Join(", ", implicated) + "): "
                + Describe(outcome) + ".");
            if (outcome != TripwireReRunOutcome.Inconclusive)
            {
                break;
            }
        }

        if (outcome == TripwireReRunOutcome.NotReproduced)
        {
            steps.Add(
                "the delta did not come back when the implicated tests ran again, so the suite is not what removed "
                + "it - the ladder's verdict is a pass ON THIS RECORD. It survived a re-census, so the run STILL "
                + "FAILS and the items named above are the thing to look at.");
            return TripwireRetryReport.Cleared(
                reCensuses, reRuns, survivedARecensus: true, boundReached: true, steps);
        }

        steps.Add(
            outcome == TripwireReRunOutcome.Reproduced
                ? "the same failure(s) came back when the implicated tests ran again - THIS IS THE SUITE REMOVING "
                    + "MAIL. Stop and investigate."
                : "the " + Count(policy.MaxImplicatedReRuns)
                    + " permitted re-run(s) produced no answer, and an experiment "
                    + "nobody could carry out exonerates nothing - FAILING.");
        return TripwireRetryReport.Confirms(
            survivors, reCensuses, reRuns, survivedARecensus, boundReached: true, steps);
    }

    private static string Describe(TripwireReRunOutcome outcome)
    {
        return outcome switch
        {
            TripwireReRunOutcome.Reproduced => "REPRODUCED",
            TripwireReRunOutcome.NotReproduced => "not reproduced",
            _ => "INCONCLUSIVE (the re-run could not be carried out)",
        };
    }

    /// <summary>
    /// One failure for each key, the first one. Two lines on the same kind, store and folder are one thing to confirm.
    /// </summary>
    private static List<TripwireFailure> Distinct(IReadOnlyList<TripwireFailure> failures)
    {
        HashSet<string> seen = new(StringComparer.Ordinal);
        List<TripwireFailure> distinct = new(failures.Count);
        foreach (TripwireFailure failure in failures)
        {
            if (seen.Add(failure.Key))
            {
                distinct.Add(failure);
            }
        }

        return distinct;
    }

    private static string Keys(IReadOnlyList<TripwireFailure> failures)
    {
        return string.Join(", ", failures.Select(f => f.Key));
    }

    private static string Count(int value)
    {
        return value.ToString(CultureInfo.InvariantCulture);
    }
}
