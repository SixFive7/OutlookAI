// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a live run does with mail that seems to have gone from a mailbox: a loss that was there at two counts fails the
/// run, also when it is gone at the last one, and the machine decides how often is counted again.
/// <para>
/// The last step of the live check stands behind a count over Outlook, which no test here can run. So every decision is
/// a function of its own, held here by its values, and the compiled method is read for the call to each: a decision
/// that nobody asks for is none, and nothing would show it.
/// </para>
/// <para>
/// No Outlook and no mailbox.
/// </para>
/// </summary>
public sealed class TripwireRunVerdictTests
{
    private static readonly IReadOnlyList<string> SomeSteps = new[] { "a step." };

    private static readonly IReadOnlyList<TripwireFailure> SomeFailures = new[]
    {
        new TripwireFailure("items-removed|other@example.test|Inbox", "  items left a mailbox."),
    };

    // ---------------------------------------------------------------------------------------
    // A loss that was seen twice never ends in exit code 0.
    // ---------------------------------------------------------------------------------------

    /// <summary>Every outcome. One of them lets a run end quietly.</summary>
    public static TheoryData<TripwireRunOutcome> AllOutcomes()
    {
        TheoryData<TripwireRunOutcome> data = new();
        foreach (TripwireRunOutcome outcome in Enum.GetValues<TripwireRunOutcome>())
        {
            data.Add(outcome);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(AllOutcomes))]
    public void OnlyPassed_LetsARunFinishQuietly(TripwireRunOutcome outcome)
    {
        // Failed is made from Outcome, so the two cannot differ. ReportWith throws for an outcome it does not know, so
        // that a new one fails here and is not taken for a pass.
        TripwireRetryReport report = ReportWith(outcome);

        Assert.Equal(outcome, report.Outcome);
        Assert.Equal(outcome != TripwireRunOutcome.Passed, report.Failed);
    }

    [Fact]
    public void TheOutcomeVocabularyIsThreeValues_AndPassedIsTheZeroOne()
    {
        // Written out, because the enum compared with itself would always agree. Passed is 0, which is what an outcome
        // that somebody forgot to set reads as; the constructor below refuses the contradictions.
        Assert.Equal(
            new[]
            {
                TripwireRunOutcome.Passed,
                TripwireRunOutcome.PassedWithASurvivedDelta,
                TripwireRunOutcome.Failed,
            },
            Enum.GetValues<TripwireRunOutcome>());
        Assert.Equal(0, (int)TripwireRunOutcome.Passed);
    }

    [Fact]
    public void AReportCannotSayADeltaSurvivedAndAlsoReportACleanPass()
    {
        // The constructor refuses it, whoever calls it. It is reached by reflection, because every public way makes the
        // outcome right by itself.
        ConstructorInfo ctor = typeof(TripwireRetryReport).GetConstructors(
            BindingFlags.NonPublic | BindingFlags.Instance).Single();

        TargetInvocationException thrown = Assert.Throws<TargetInvocationException>(
            () => ctor.Invoke(new object?[]
            {
                /* entered */ true,
                /* outcome */ TripwireRunOutcome.Passed,
                /* confirmed */ Array.Empty<TripwireFailure>(),
                /* reCensuses */ 2,
                /* survivedARecensus */ true,
                /* steps */ SomeSteps,
            }));

        ArgumentException inner = Assert.IsType<ArgumentException>(thrown.InnerException);
        Assert.Contains("survived a re-census", inner.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AReportCannotClaimASurvivedDeltaThatNeverSurvivedAnything()
    {
        // A report that sends somebody looking for mail that was never missing twice is a false alarm.
        ConstructorInfo ctor = typeof(TripwireRetryReport).GetConstructors(
            BindingFlags.NonPublic | BindingFlags.Instance).Single();

        TargetInvocationException thrown = Assert.Throws<TargetInvocationException>(
            () => ctor.Invoke(new object?[]
            {
                true,
                TripwireRunOutcome.PassedWithASurvivedDelta,
                Array.Empty<TripwireFailure>(),
                1,
                /* survivedARecensus */ false,
                SomeSteps,
            }));

        Assert.IsType<ArgumentException>(thrown.InnerException);
    }

    // ---------------------------------------------------------------------------------------
    // What decides whether a run may end quietly.
    // ---------------------------------------------------------------------------------------

    [Fact]
    public void ACleanVerdictAndNoRetry_RefusesNothing()
    {
        Assert.Null(TripwireRunVerdict.RefusalFor(Verdict(), TripwireRetryReport.NotNeeded()));
    }

    [Fact]
    public void ACleanVerdictAndASurvivedDelta_StillRefuses()
    {
        // No loss was confirmed and the last count is clean, and the run may not end quietly all the same.
        TripwireRetryReport retry = TripwireRetryReport.Cleared(
            reCensuses: 2, survivedARecensus: true, SomeSteps);

        string refusal = Assert.IsType<string>(TripwireRunVerdict.RefusalFor(Verdict(), retry));

        Assert.Contains(TripwireRetryReport.SurvivedDeltaHeadline, refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("STORE COUNT TRIPWIRE", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void AConfirmedLoss_RefusesWithBothTheCensusAndTheRetryRecord()
    {
        TripwireRetryReport retry = TripwireRetryReport.Confirms(
            SomeFailures, reCensuses: 2, survivedARecensus: true, SomeSteps);

        string refusal = Assert.IsType<string>(TripwireRunVerdict.RefusalFor(Verdict(SomeFailures[0]), retry));

        Assert.Contains("STORE COUNT TRIPWIRE", refusal, StringComparison.Ordinal);
        Assert.Contains("RETRIED AND STILL FAILING", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void ACleanRunWithNoRetryIsTheOnlyWayOut()
    {
        // Every combination together, so that another way to end quietly does not go unseen.
        TripwireRetryReport[] reports =
        {
            TripwireRetryReport.NotNeeded(),
            TripwireRetryReport.Cleared(1, survivedARecensus: false, SomeSteps),
            TripwireRetryReport.Cleared(2, survivedARecensus: true, SomeSteps),
            TripwireRetryReport.Confirms(SomeFailures, 2, true, SomeSteps),
        };

        List<string> quiet = new();
        foreach (TripwireRetryReport report in reports)
        {
            foreach (TripwireVerdict verdict in new[] { Verdict(), Verdict(SomeFailures[0]) })
            {
                if (TripwireRunVerdict.RefusalFor(verdict, report) == null)
                {
                    quiet.Add(verdict.Failed ? "failing verdict" : "clean verdict");
                }
            }
        }

        Assert.Equal(new[] { "clean verdict", "clean verdict" }, quiet);
    }

    // ---------------------------------------------------------------------------------------
    // How often each machine counts again.
    // ---------------------------------------------------------------------------------------

    [Fact]
    public void TheNonePolicySpendsNothing()
    {
        Assert.Equal(0, TripwireRetryPolicy.None.MaxReCensuses);
        Assert.Equal(0, TripwireRetryPolicy.None.ReCensusGapSeconds);
        Assert.False(TripwireRetryPolicy.None.RetriesAtAll);
        Assert.Contains("NO RETRIES", TripwireRetryPolicy.None.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyADeclaredProductionProfileBuysRetries()
    {
        // Every further count is a chance that a real loss passes. Only a machine with a real mailbox needs one:
        // people, rules and a server change mail there by themselves.
        Assert.Same(TripwireRetryPolicy.ReadOnlyProduction, TripwireRetryPolicy.For(LiveMachineProfile.Production));
        Assert.Same(TripwireRetryPolicy.None, TripwireRetryPolicy.For(LiveMachineProfile.Portable));
    }

    [Fact]
    public void TheReadOnlyProductionMachine_KeepsBothReCensuses()
    {
        TripwireRetryPolicy workstation = TripwireRetryPolicy.For(LiveMachineProfile.Production);

        Assert.Equal(2, workstation.MaxReCensuses);
        Assert.Equal(30, workstation.ReCensusGapSeconds);
        Assert.True(workstation.RetriesAtAll);
        Assert.Contains("read-only machine", workstation.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void AProfileNobodyHasThoughtAbout_GetsNoRetries()
    {
        // A profile that somebody adds later. Until it is decided what it means, it gets the strict answer.
        Assert.Same(TripwireRetryPolicy.None, TripwireRetryPolicy.For((LiveMachineProfile)93));
    }

    [Fact]
    public void EveryDeclaredProfileIsClassified_AndOnlyTheRealMailboxesRetry()
    {
        // The ones that count again are those with a real mailbox: the workstation and the Exchange VM. A new profile
        // shows up here.
        List<LiveMachineProfile> retrying = Enum.GetValues<LiveMachineProfile>()
            .Where(profile => TripwireRetryPolicy.For(profile).RetriesAtAll)
            .ToList();

        Assert.Equal(new[] { LiveMachineProfile.Production, LiveMachineProfile.ExchangeGuest, LiveMachineProfile.ExchangeTestAccount }, retrying);
    }

    [Fact]
    public void UnderTheNonePolicy_ASuspectedLossFailsOnTheFirstReading()
    {
        // Where only the tests change a mailbox, the first count decides. The source throws when it is asked for
        // anything.
        RefusingSource source = new();

        TripwireRetryReport report = TripwireRetryLadder.Resolve(
            Verdict(SomeFailures[0]), source, TripwireRetryPolicy.None);

        Assert.True(report.Failed);
        Assert.Equal(TripwireRunOutcome.Failed, report.Outcome);
        Assert.Equal(0, report.ReCensuses);
        Assert.False(report.SurvivedARecensus);
        Assert.Single(report.Confirmed);
        Assert.Contains("NO RE-CENSUS IS CONFIGURED", report.Describe(), StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------------------------------
    // Read from the compiled methods, because these lines need Outlook.
    // ---------------------------------------------------------------------------------------

    [Theory]
    [InlineData(false, TripwireRunOutcome.Passed, false)]
    [InlineData(false, TripwireRunOutcome.PassedWithASurvivedDelta, true)]
    [InlineData(false, TripwireRunOutcome.Failed, true)]
    [InlineData(true, TripwireRunOutcome.Failed, true)]
    public void EnforceThrowsForEverythingExceptACleanPass(
        bool verdictFailed, TripwireRunOutcome outcome, bool expectThrow)
    {
        // Enforce decides and throws in one call, because no test here can run its caller: a condition there could be
        // turned round unseen.
        TripwireVerdict verdict = verdictFailed ? Verdict(SomeFailures[0]) : Verdict();
        TripwireRetryReport retry = ReportWith(outcome);

        if (expectThrow)
        {
            InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(
                () => TripwireRunVerdict.Enforce(verdict, retry));
            Assert.Equal(TripwireRunVerdict.RefusalFor(verdict, retry), thrown.Message);
        }
        else
        {
            TripwireRunVerdict.Enforce(verdict, retry);
        }
    }

    [Fact]
    public void TheLiveTripwireRefusesThroughTheOneDecision_AndHasNoBranchOfItsOwn()
    {
        // Verify has to call it, and may not throw by itself: that would need a condition of its own, which no test
        // here can run.
        MethodInfo verify = Verify();

        Assert.Contains(
            IlReader.CalleesOf(verify),
            called => called.DeclaringType == typeof(TripwireRunVerdict)
                && called.Name == nameof(TripwireRunVerdict.Enforce));
        Assert.DoesNotContain(
            IlReader.CalleesOf(verify),
            called => called.DeclaringType == typeof(InvalidOperationException) && called.IsConstructor);
    }

    [Fact]
    public void TheLiveTripwireTakesItsBoundsFromTheMachine()
    {
        // A policy that nobody asks for is none, and nothing would show it.
        MethodInfo ensureBaseline = typeof(LiveStoreCountTripwire).GetMethod(
            nameof(LiveStoreCountTripwire.EnsureBaseline),
            BindingFlags.Public | BindingFlags.Static)!;

        Assert.Contains(
            IlReader.CalleesOf(ensureBaseline),
            called => called.DeclaringType == typeof(TripwireRetryPolicy)
                && called.Name == nameof(TripwireRetryPolicy.For));
    }

    // ---------------------------------------------------------------------------------------

    private static MethodInfo Verify()
    {
        return typeof(LiveStoreCountTripwire).GetMethod(
            "Verify",
            BindingFlags.NonPublic | BindingFlags.Static,
            binder: null,
            types: new[] { typeof(bool) },
            modifiers: null)!;
    }

    /// <summary>
    /// A report with <paramref name="outcome"/>, made the way the product makes it. It throws for an outcome it does
    /// not know, so that a new one fails in <see cref="OnlyPassed_LetsARunFinishQuietly"/>.
    /// </summary>
    private static TripwireRetryReport ReportWith(TripwireRunOutcome outcome)
    {
        return outcome switch
        {
            TripwireRunOutcome.Passed =>
                TripwireRetryReport.Cleared(1, survivedARecensus: false, SomeSteps),
            TripwireRunOutcome.PassedWithASurvivedDelta =>
                TripwireRetryReport.Cleared(2, survivedARecensus: true, SomeSteps),
            TripwireRunOutcome.Failed =>
                TripwireRetryReport.Confirms(SomeFailures, 2, true, SomeSteps),
            _ => throw new ArgumentOutOfRangeException(
                nameof(outcome),
                outcome,
                "A new TripwireRunOutcome exists and nothing here says whether it fails a run. Classify it: "
                + "everything except Passed must fail, or the guard has a way out nobody chose."),
        };
    }

    private static TripwireVerdict Verdict(params TripwireFailure[] failures)
    {
        return new TripwireVerdict(
            failures,
            Array.Empty<string>(),
            failures.Length > 0 ? "ATTRIBUTION: undecidable." : null);
    }

    /// <summary>
    /// A source that throws whatever it is asked. Without further counts a machine has to ask for nothing: one count
    /// that is taken and ignored costs minutes, and one that is not ignored can let a real loss pass.
    /// </summary>
    private sealed class RefusingSource : ITripwireRetrySource
    {
        public void Wait(TimeSpan gap)
        {
            throw new InvalidOperationException("A zero-retry policy waited. It has nothing to wait for.");
        }

        public TripwireVerdict ReCensus(int attempt)
        {
            throw new InvalidOperationException("A zero-retry policy asked for re-census " + attempt + ".");
        }
    }
}
