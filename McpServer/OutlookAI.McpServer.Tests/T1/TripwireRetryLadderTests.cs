// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the check does with mail that seems to have gone: count again, and run the tests again only when the loss is
/// still there, both a limited number of times. Every further look is a chance that a real loss passes, so the number
/// of counts and of runs is held here, and the words of the report: nobody can judge a retry that the output does not
/// show.
/// <para>
/// The counts come from a stand-in. No Outlook, no mailbox and no waiting.
/// </para>
/// </summary>
public sealed class TripwireRetryLadderTests
{
    private const string LostFromInbox = "items-removed|other@example.test|Inbox";
    private const string LostFromArchive = "items-removed|other@example.test|Archive";
    private const string FolderGone = "folder-removed|other@example.test|2019";

    /// <summary>What one comparison found, with the keys the check gives.</summary>
    private static TripwireVerdict Verdict(params string[] keys)
    {
        List<TripwireFailure> failures = keys
            .Select(key => new TripwireFailure(key, "  " + key + ": items left a mailbox the suite may not touch."))
            .ToList();
        return new TripwireVerdict(
            failures,
            new[] { "  churn: mail arrived somewhere else." },
            failures.Count > 0 ? "ATTRIBUTION: undecidable." : null);
    }

    [Fact]
    public void ADeltaThatIsGoneOnTheFirstReCensus_PassesAndSaysItRetried()
    {
        // Nothing is missing at the second count, so there is no third. The stand-in throws when it is asked for one.
        FakeCensusSource source = new(Verdict());

        TripwireRetryReport report = TripwireRetryLadder.Resolve(
            Verdict(LostFromInbox, FolderGone), source);

        Assert.False(report.Failed);
        Assert.Empty(report.Confirmed);
        Assert.Equal(1, source.ReCensuses);
        Assert.Equal(0, source.ReRuns);
        Assert.False(report.SurvivedARecensus);
        Assert.False(report.BoundReached);

        // A run that needed a second count must not look like one that did not.
        Assert.True(report.Entered);
        Assert.Equal("retry: 1 re-census(es), 0 re-run(s), verdict PASSED", report.Summary);
        Assert.Contains("RETRIED AND PASSED", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("post-run census: 2 suspected failure(s)", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("re-census 1 of 2", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("cleared: " + LostFromInbox, report.Describe(), StringComparison.Ordinal);
        Assert.Contains("two censuses agree", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ADeltaThatSurvivesOneReCensusAndThenClears_ReadsAsAPassAndStillFailsTheRun()
    {
        // What is still gone at a second count is no chance. The report says passed and the run fails all the same: the
        // mails were gone twice.
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict());

        TripwireRetryReport report = TripwireRetryLadder.Resolve(
            Verdict(LostFromInbox, FolderGone), source);

        Assert.Equal(TripwireRunOutcome.PassedWithASurvivedDelta, report.Outcome);
        Assert.True(report.Failed);
        Assert.Empty(report.Confirmed);
        Assert.Equal(2, source.ReCensuses);
        Assert.Equal(0, source.ReRuns);
        Assert.True(report.SurvivedARecensus);
        Assert.Equal(
            "retry: 2 re-census(es), 0 re-run(s), verdict PASSED WITH A SURVIVED DELTA (fails the run)",
            report.Summary);
        Assert.Contains("PASSED WITH A SURVIVED DELTA", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("STILL EXITS NON-ZERO", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("PERSISTED 1 of 2", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("cleared: " + FolderGone, report.Describe(), StringComparison.Ordinal);
        Assert.Contains("persisted 0 of 1", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ADeltaThatSurvivesBothReCensuses_SpendsExactlyTwoAndEscalates()
    {
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox));

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        // Two, and then the tests again.
        Assert.Equal(2, source.ReCensuses);
        Assert.Equal(new[] { 1, 2 }, source.ReCensusAttempts);
        Assert.Equal(1, source.ReRuns);
        Assert.True(report.BoundReached);
        Assert.True(report.Failed);
        Assert.Equal(LostFromInbox, Assert.Single(report.Confirmed).Key);
        Assert.Contains("BOUND REACHED", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("escalation, not a give-up", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheCappedReRun_ClearsTheDeltaWhenItDoesNotReproduce_AndTheRunStillFails()
    {
        // A mail that a person deleted does not go once more when the tests run again, and a test that deletes does it
        // again. That clears the tests and not the run: the mails are gone, and the second run only says that the tests
        // did not take them.
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.NotReproduced,
            Implicated = new[] { "LiveMoveArchive", "LivePhase4" },
        };

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        Assert.Equal(TripwireRunOutcome.PassedWithASurvivedDelta, report.Outcome);
        Assert.True(report.Failed);
        Assert.Empty(report.Confirmed);
        Assert.Equal(1, source.ReRuns);
        Assert.True(report.BoundReached);
        Assert.Equal(
            "retry: 2 re-census(es), 1 re-run(s), verdict PASSED WITH A SURVIVED DELTA (fails the run)",
            report.Summary);

        // A pass that took a second run says all that led to it.
        Assert.Contains(
            "re-run 1 of 1 over 2 implicated selection(s) (LiveMoveArchive, LivePhase4): not reproduced",
            report.Describe(),
            StringComparison.Ordinal);
        Assert.Contains("pass ON THIS RECORD", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("the run STILL FAILS", report.Describe(), StringComparison.Ordinal);
        Assert.Contains(LostFromInbox, report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheCappedReRun_FailsLoudlyWhenItReproduces()
    {
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.Reproduced,
            Implicated = new[] { "LiveMoveArchive" },
        };

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        Assert.True(report.Failed);
        Assert.Equal(LostFromInbox, Assert.Single(report.Confirmed).Key);
        Assert.Equal(1, source.ReRuns);
        Assert.Equal("retry: 2 re-census(es), 1 re-run(s), verdict FAILED", report.Summary);
        Assert.Contains("RETRIED AND STILL FAILING", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("): REPRODUCED.", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("THIS IS THE SUITE REMOVING MAIL", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void AReRunThatCouldNotBeCarriedOut_FailsRatherThanExonerating()
    {
        // A second run that did not happen proves nothing.
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.Inconclusive,
        };

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        Assert.True(report.Failed);
        Assert.Equal(1, source.ReRuns);
        Assert.Contains("INCONCLUSIVE", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("exonerates nothing", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void NothingPlausiblyImplicated_FailsInsteadOfPassingForWantOfAnExperiment()
    {
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.NotReproduced,
            Implicated = Array.Empty<string>(),
        };

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        Assert.True(report.Failed);
        Assert.Equal(0, source.ReRuns);
        Assert.True(report.BoundReached);
        Assert.Contains("nothing to re-run", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheBoundsAreTwoReCensusesThirtySecondsApartAndOneReRun()
    {
        // Written out, because a constant compared with itself would always agree. Two more counts of about 17 s each
        // are little beside a live run of some 27 minutes.
        Assert.Equal(2, TripwireRetryLadder.MaxReCensuses);
        Assert.Equal(30, TripwireRetryLadder.ReCensusGapSeconds);
        Assert.Equal(1, TripwireRetryLadder.MaxImplicatedReRuns);
        Assert.Equal(TimeSpan.FromSeconds(30), TripwireRetryLadder.ReCensusGap);

        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.Reproduced,
        };

        TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        // All of them used, and not one more: the stand-in throws at a third count.
        Assert.Equal(2, source.ReCensuses);
        Assert.Equal(1, source.ReRuns);
        Assert.Equal(new[] { TimeSpan.FromSeconds(30), TimeSpan.FromSeconds(30) }, source.Waits);
    }

    [Fact]
    public void AFailureThatAppearsONLYDuringAReCensus_IsNamedButNeverConfirmed()
    {
        // Only what is missing at every count is confirmed. The rest is still named.
        FakeCensusSource source = new(Verdict(LostFromArchive));

        TripwireRetryReport report = TripwireRetryLadder.Resolve(Verdict(LostFromInbox), source);

        Assert.False(report.Failed);
        Assert.Contains("new since the post-run census: " + LostFromArchive, report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TwoFailureLinesWithTheSameKey_AreOneThingToConfirm()
    {
        // A mailbox that gave the same line twice has lost one thing.
        TripwireVerdict suspected = new(
            new[]
            {
                new TripwireFailure(LostFromInbox, "  first line."),
                new TripwireFailure(LostFromInbox, "  second line, same key."),
            },
            Array.Empty<string>(),
            "ATTRIBUTION: undecidable.");
        FakeCensusSource source = new(Verdict(LostFromInbox), Verdict(LostFromInbox))
        {
            ReRunOutcome = TripwireReRunOutcome.Reproduced,
        };

        TripwireRetryReport report = TripwireRetryLadder.Resolve(suspected, source);

        Assert.True(report.Failed);
        Assert.Single(report.Confirmed);
        Assert.Contains("post-run census: 1 suspected failure(s)", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void ACleanVerdictIsNeverRetried()
    {
        // Counting again can only turn a pass into a failure.
        FakeCensusSource source = new();

        Assert.Throws<ArgumentException>(() => TripwireRetryLadder.Resolve(Verdict(), source));
        Assert.Equal(0, source.ReCensuses);
    }

    [Fact]
    public void ARunThatNeverSuspectedAnything_ReportsThatToo()
    {
        TripwireRetryReport report = TripwireRetryReport.NotNeeded();

        Assert.False(report.Entered);
        Assert.False(report.Failed);
        Assert.Equal(0, report.ReCensuses);
        Assert.Equal(0, report.ReRuns);
        Assert.Equal("retry: none needed", report.Summary);
        Assert.Contains("no retry", report.Describe(), StringComparison.Ordinal);
        Assert.DoesNotContain("RETRIED", report.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheLiveTripwireReallyGoesThroughTheLadder_ReadOutOfTheCompiledIl()
    {
        // The live check needs Outlook, so its compiled method is read. A policy that nobody asks for is none, and
        // nothing would show it.
        MethodInfo verify = typeof(LiveStoreCountTripwire).GetMethod(
            "Verify",
            BindingFlags.NonPublic | BindingFlags.Static,
            binder: null,
            types: new[] { typeof(bool) },
            modifiers: null)!;

        Assert.Contains(
            MethodsCalledBy(verify),
            called => called.DeclaringType == typeof(TripwireRetryLadder)
                && called.Name == nameof(TripwireRetryLadder.Resolve));
    }

    /// <summary>
    /// Every method that one method calls. <c>call</c> is 0x28 and <c>callvirt</c> 0x6F, each with a token of four
    /// bytes after it. The token is looked up, so a byte that only looks like a call does not count.
    /// </summary>
    private static List<MethodBase> MethodsCalledBy(MethodInfo method)
    {
        byte[] il = method.GetMethodBody()!.GetILAsByteArray()!;
        List<MethodBase> called = new();
        for (int i = 0; i + 4 < il.Length; i++)
        {
            if (il[i] != 0x28 && il[i] != 0x6F)
            {
                continue;
            }

            int token = il[i + 1] | (il[i + 2] << 8) | (il[i + 3] << 16) | (il[i + 4] << 24);
            try
            {
                MethodBase? resolved = method.Module.ResolveMethod(token);
                if (resolved != null)
                {
                    called.Add(resolved);
                }
            }
            catch (ArgumentException)
            {
                // No call: the bytes only looked like one.
            }
        }

        return called;
    }

    /// <summary>
    /// Gives the counts it was made with, in turn, and throws when it is asked for one more: a check without a limit
    /// then fails at once and does not hang.
    /// </summary>
    private sealed class FakeCensusSource : ITripwireRetrySource
    {
        private readonly Queue<TripwireVerdict> _scripted;

        internal FakeCensusSource(params TripwireVerdict[] censuses)
        {
            _scripted = new Queue<TripwireVerdict>(censuses);
        }

        internal TripwireReRunOutcome ReRunOutcome { get; init; } = TripwireReRunOutcome.Inconclusive;

        internal IReadOnlyList<string> Implicated { get; init; } = new[] { "LivePhase1" };

        internal int ReCensuses { get; private set; }

        internal int ReRuns { get; private set; }

        internal List<int> ReCensusAttempts { get; } = new();

        internal List<TimeSpan> Waits { get; } = new();

        public void Wait(TimeSpan gap)
        {
            Waits.Add(gap);
        }

        public TripwireVerdict ReCensus(int attempt)
        {
            ReCensuses++;
            ReCensusAttempts.Add(attempt);
            if (_scripted.Count == 0)
            {
                throw new InvalidOperationException(
                    "The ladder asked for re-census " + attempt + ", which is more than this case scripted. "
                    + "Either the bound was raised or the stop-when-two-censuses-agree rule stopped working.");
            }

            return _scripted.Dequeue();
        }

        public IReadOnlyList<string> ImplicatedBy(IReadOnlyList<TripwireFailure> persisting)
        {
            Assert.NotEmpty(persisting);
            return Implicated;
        }

        public TripwireReRunOutcome ReRun(IReadOnlyList<string> implicated, int attempt)
        {
            ReRuns++;
            if (ReRuns > 1)
            {
                throw new InvalidOperationException(
                    "The ladder ran the implicated tests " + ReRuns + " times. One re-run is the bound; an "
                    + "experiment repeated until it gives the answer you wanted is not evidence.");
            }

            Assert.NotEmpty(implicated);
            Assert.Equal(ReRuns, attempt);
            return ReRunOutcome;
        }
    }
}
