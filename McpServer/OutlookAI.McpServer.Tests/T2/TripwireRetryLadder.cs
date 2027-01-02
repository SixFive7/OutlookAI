// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the steps of the ladder mean for the run. Two of the three read as a pass, and only one of them lets the run pass.
/// </summary>
public enum TripwireRunOutcome
{
    /// <summary>Nothing was suspected, or the loss was gone at the first further count. Only this lets the run pass.</summary>
    Passed = 0,

    /// <summary>
    /// The loss was still there at a further count, so the items were gone at two counts, and then it cleared at a later one. It
    /// reads as a pass and fails the run all the same, because otherwise a real loss of mail could end as a run that passed.
    /// </summary>
    PassedWithASurvivedDelta = 1,

    /// <summary>The loss was still there after everything the ladder may do.</summary>
    Failed = 2,
}

/// <summary>
/// How far the ladder may go on one machine. The rules are the ladder's own and the same everywhere; only these numbers differ.
/// <para>
/// A further count asks whether the mailbox came to rest. That makes sense only where something else than the tests changes a
/// mailbox. On the two offline test machines nothing does: the mailboxes are data files, nobody is at the keyboard, and mail
/// goes only to a sink on the machine itself. So the first count is the verdict there.
/// </para>
/// <para>
/// A profile this does not know gets nothing either, because every further look is a chance to take a real loss for none.
/// </para>
/// <para>
/// A further count only reads. No machine runs its tests again to see whether the loss comes back: that is another live run, of
/// tests that write too, in a mailbox that may just have lost mail.
/// </para>
/// </summary>
public sealed class TripwireRetryPolicy
{
    private TripwireRetryPolicy(string name, int maxReCensuses, int reCensusGapSeconds)
    {
        if (maxReCensuses < 0 || reCensusGapSeconds < 0)
        {
            throw new ArgumentException("A retry policy cannot spend a negative number of anything.", nameof(name));
        }

        Name = name;
        MaxReCensuses = maxReCensuses;
        ReCensusGapSeconds = reCensusGapSeconds;
    }

    /// <summary>
    /// For the maintainer's workstation, where nothing may be written: two further counts about 30 s apart. A loss that is still
    /// there after both fails the run.
    /// </summary>
    public static TripwireRetryPolicy ReadOnlyProduction { get; } = new(
        "Production, read-only machine",
        TripwireRetryLadder.MaxReCensuses,
        TripwireRetryLadder.ReCensusGapSeconds);

    /// <summary>
    /// For the Exchange VM: two further counts about 30 s apart, because the real mailbox there changes by itself - it syncs,
    /// has rules on the server and a retention policy, mail arrives, and its owner may be at work in it on another device. That
    /// holds whether the VM may write or not.
    /// </summary>
    public static TripwireRetryPolicy ExchangeGuest { get; } = new(
        "ExchangeGuest (a real Exchange mailbox syncs and has an owner)",
        TripwireRetryLadder.MaxReCensuses,
        TripwireRetryLadder.ReCensusGapSeconds);

    /// <summary>
    /// No further look: the count after the run is the verdict. For a machine on which only the tests change a mailbox, and for
    /// one that declares no profile this knows.
    /// </summary>
    public static TripwireRetryPolicy None { get; } = new("None", 0, 0);

    /// <summary>Its name in the run's output.</summary>
    public string Name { get; }

    /// <summary>How many further counts a suspected loss gets at most.</summary>
    public int MaxReCensuses { get; }

    /// <summary>The seconds between two counts.</summary>
    public int ReCensusGapSeconds { get; }

    /// <summary>The time between two counts.</summary>
    public TimeSpan ReCensusGap => TimeSpan.FromSeconds(ReCensusGapSeconds);

    /// <summary>True when a suspected loss gets any further look at all.</summary>
    public bool RetriesAtAll => MaxReCensuses > 0;

    /// <summary>
    /// The bounds for a machine: those of the Exchange VM for its two profiles, <see cref="ReadOnlyProduction"/> for a
    /// Production profile, and <see cref="None"/> for <see cref="LiveMachineProfile.Portable"/> and for a value this does not
    /// know.
    /// </summary>
    public static TripwireRetryPolicy For(LiveMachineProfile profile)
    {
        return profile switch
        {
            // With the test account the VM still has the real mailbox beside it, which syncs and has an owner.
            LiveMachineProfile.ExchangeGuest or LiveMachineProfile.ExchangeTestAccount => ExchangeGuest,
            LiveMachineProfile.Production => ReadOnlyProduction,
            _ => None,
        };
    }

    /// <summary>One line for the run's output that says which bounds it got.</summary>
    public string Describe()
    {
        return RetriesAtAll
            ? "policy " + Name + ": at most " + MaxReCensuses + " re-census(es) ~" + ReCensusGapSeconds
                + " s apart"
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
        bool survivedARecensus,
        IReadOnlyList<string> steps)
    {
        // The tripwire throws on Failed, and Failed follows from Outcome. So with these two checks no report can say that a loss
        // was seen at two counts and let the run pass, whoever makes it.
        if (survivedARecensus && outcome == TripwireRunOutcome.Passed)
        {
            throw new ArgumentException(
                "A tripwire retry report cannot say a suspected loss survived a re-census and also report a "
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
        SurvivedARecensus = survivedARecensus;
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

    /// <summary>
    /// True when a loss was still there at a further count. From then on it counts as real, whatever the verdict becomes.
    /// </summary>
    public bool SurvivedARecensus { get; }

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
                    + ReCensuses + (ReCensuses == 1 ? " re-census." : " re-censuses.");
            }

            return Outcome == TripwireRunOutcome.PassedWithASurvivedDelta
                ? "[tripwire] " + SurvivedDeltaHeadline + ": a suspected loss survived at least one re-census "
                    + "before it cleared, so the items really were gone at two separate readings. The retry "
                    + "ladder's verdict is a pass and the run still exits non-zero - a delta that survived a "
                    + "reading is the one case in which real mail loss could end as a green run. "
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

            return "retry: " + ReCensuses + " re-census(es), verdict "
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
            survivedARecensus: false,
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
        int reCensuses, bool survivedARecensus, IReadOnlyList<string> steps)
    {
        return new TripwireRetryReport(
            entered: true,
            outcome: survivedARecensus
                ? TripwireRunOutcome.PassedWithASurvivedDelta
                : TripwireRunOutcome.Passed,
            confirmed: Array.Empty<TripwireFailure>(),
            reCensuses,
            survivedARecensus,
            steps);
    }

    internal static TripwireRetryReport Confirms(
        IReadOnlyList<TripwireFailure> confirmed,
        int reCensuses,
        bool survivedARecensus,
        IReadOnlyList<string> steps)
    {
        return new TripwireRetryReport(
            entered: true,
            outcome: TripwireRunOutcome.Failed,
            confirmed,
            reCensuses,
            survivedARecensus,
            steps);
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
/// <b>Is the loss real?</b> A further count answers that: Outlook does not always list a folder the same way while it is busy,
/// and a loss that is gone when the same first count is compared again was a misreading.
/// </para>
/// <para>
/// <b>The steps.</b> The count after the run fails; then up to <see cref="MaxReCensuses"/> further counts,
/// <see cref="ReCensusGapSeconds"/> s apart, each keeping only the losses that are still there by
/// <see cref="TripwireFailure.Key"/>; and if any is left, the run fails. It stops as soon as nothing is left, and every step is
/// in <see cref="TripwireRetryReport.Steps"/>. A count of a whole profile took 16.9 s for 5 stores, about 160 folders and 2,000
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

    /// <summary>
    /// Takes the steps for one suspected loss and returns the verdict with everything it did, with the bounds of a machine. With
    /// none, the count after the run is the verdict.
    /// </summary>
    /// <param name="suspected">The comparison after the run that failed. One that did not is refused.</param>
    /// <param name="source">Where the further counts come from.</param>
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

        // Two lines on the same kind, store and folder are one thing to confirm.
        List<TripwireFailure> survivors =
            suspected.FailureRecords.DistinctBy(f => f.Key, StringComparer.Ordinal).ToList();
        HashSet<string> everSeen = new(survivors.Select(f => f.Key), StringComparer.Ordinal);
        List<string> steps = new()
        {
            "post-run census: " + survivors.Count + " suspected failure(s) - " + Keys(survivors) + ". "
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
                "re-census " + reCensuses + " of " + policy.MaxReCensuses + " (~"
                + policy.ReCensusGapSeconds + " s later): "
                + (persisted.Count > 0 ? "PERSISTED " : "persisted ") + persisted.Count + " of "
                + survivors.Count + "; cleared: " + (cleared.Count == 0 ? "none" : Keys(cleared))
                + "; new since the post-run census: "
                + (appeared.Count == 0 ? "none" : string.Join(", ", appeared)) + ".");

            survivors = persisted;
            survivedARecensus = survivedARecensus || survivors.Count > 0;
        }

        if (survivors.Count == 0)
        {
            steps.Add(
                "nothing that failed the post-run census was still failing " + reCensuses + " reading(s) later. "
                + (survivedARecensus
                    ? "It was still there at a reading before that one, so the items were gone twice and the run fails."
                    : "The two censuses agree, so this was enumeration noise and the run passes."));
            return TripwireRetryReport.Cleared(reCensuses, survivedARecensus, steps);
        }

        steps.Add(
            policy.MaxReCensuses == 0
                ? "NO RE-CENSUS IS CONFIGURED on this machine profile (" + policy.Name + "), so the post-run "
                    + "census is the verdict: " + survivors.Count + " failure(s) - " + Keys(survivors)
                    + ". Nothing but the suite changes a mailbox here, so a count change outside the hub is a "
                    + "fault by definition and there is no second reading that could make it not one."
                : "BOUND REACHED: all " + policy.MaxReCensuses + " re-census(es) are spent and "
                    + survivors.Count + " failure(s) survived every one - " + Keys(survivors)
                    + " - FAILING.");

        return TripwireRetryReport.Confirms(survivors, reCensuses, survivedARecensus, steps);
    }

    private static string Keys(IReadOnlyList<TripwireFailure> failures)
    {
        return string.Join(", ", failures.Select(f => f.Key));
    }
}
