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
/// No Outlook, no mailbox, and no process is started.
/// </para>
/// </summary>
public sealed class TripwireReRunDriverTests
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
                /* reRuns */ 1,
                /* survivedARecensus */ true,
                /* boundReached */ true,
                /* steps */ SomeSteps,
            }));

        ArgumentException inner = Assert.IsType<ArgumentException>(thrown.InnerException);
        Assert.Contains("SURVIVED a re-census", inner.Message, StringComparison.Ordinal);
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
                0,
                /* survivedARecensus */ false,
                false,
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
    public void ACleanVerdictAndASurvivedDelta_STILLREFUSES()
    {
        // No loss was confirmed and the last count is clean, and the run may not end quietly all the same.
        TripwireRetryReport retry = TripwireRetryReport.Cleared(
            reCensuses: 2, reRuns: 1, survivedARecensus: true, boundReached: true, SomeSteps);

        string refusal = Assert.IsType<string>(TripwireRunVerdict.RefusalFor(Verdict(), retry));

        Assert.Contains(TripwireRetryReport.SurvivedDeltaHeadline, refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("STORE COUNT TRIPWIRE", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void AConfirmedLoss_RefusesWithBothTheCensusAndTheRetryRecord()
    {
        TripwireRetryReport retry = TripwireRetryReport.Confirms(
            SomeFailures, reCensuses: 2, reRuns: 1, survivedARecensus: true, boundReached: true, SomeSteps);

        string refusal = Assert.IsType<string>(TripwireRunVerdict.RefusalFor(Verdict(SomeFailures[0]), retry));

        Assert.Contains("STORE COUNT TRIPWIRE", refusal, StringComparison.Ordinal);
        Assert.Contains("RETRIED AND STILL FAILING", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void ACleanRunWithNoRetryIsTheONLYWayOut()
    {
        // Every combination together, so that another way to end quietly does not go unseen.
        TripwireRetryReport[] reports =
        {
            TripwireRetryReport.NotNeeded(),
            TripwireRetryReport.Cleared(1, 0, survivedARecensus: false, boundReached: false, SomeSteps),
            TripwireRetryReport.Cleared(2, 1, survivedARecensus: true, boundReached: true, SomeSteps),
            TripwireRetryReport.Confirms(SomeFailures, 2, 1, true, true, SomeSteps),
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
    public void TheProductionPolicyIsTheThreeMeasuredNumbers()
    {
        // Written out, because a constant compared with itself would always agree. Two more counts of about 17 s each
        // are little beside a live run of some 27 minutes.
        Assert.Equal(2, TripwireRetryPolicy.Production.MaxReCensuses);
        Assert.Equal(30, TripwireRetryPolicy.Production.ReCensusGapSeconds);
        Assert.Equal(1, TripwireRetryPolicy.Production.MaxImplicatedReRuns);
        Assert.Equal(TimeSpan.FromSeconds(30), TripwireRetryPolicy.Production.ReCensusGap);
        Assert.True(TripwireRetryPolicy.Production.RetriesAtAll);
    }

    [Fact]
    public void TheNonePolicySpendsNothing()
    {
        Assert.Equal(0, TripwireRetryPolicy.None.MaxReCensuses);
        Assert.Equal(0, TripwireRetryPolicy.None.ReCensusGapSeconds);
        Assert.Equal(0, TripwireRetryPolicy.None.MaxImplicatedReRuns);
        Assert.False(TripwireRetryPolicy.None.RetriesAtAll);
        Assert.Contains("NO RETRIES", TripwireRetryPolicy.None.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyADeclaredProductionProfileBuysRetries()
    {
        // Every further count is a chance that a real loss passes. Only a machine with a real mailbox needs one:
        // people, rules and a server change mail there by themselves. A Production machine may not write, so it counts
        // again and runs no test again.
        Assert.Same(TripwireRetryPolicy.ReadOnlyProduction, TripwireRetryPolicy.For(LiveMachineProfile.Production));
        Assert.Same(TripwireRetryPolicy.None, TripwireRetryPolicy.For(LiveMachineProfile.Portable));
    }

    // ---------------------------------------------------------------------------------------
    // A machine that may not write counts again and runs no test again.
    // ---------------------------------------------------------------------------------------

    [Fact]
    public void TheReadOnlyProductionMachine_KeepsBothReCensuses_AndHasNoReRun()
    {
        TripwireRetryPolicy workstation = TripwireRetryPolicy.For(LiveMachineProfile.Production);

        Assert.Equal(2, workstation.MaxReCensuses);
        Assert.Equal(30, workstation.ReCensusGapSeconds);
        Assert.True(workstation.RetriesAtAll);
        Assert.Equal(0, workstation.MaxImplicatedReRuns);
        Assert.Contains("read-only machine", workstation.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void NoMachineProfile_DeclaredOrNot_ReachesTheReRunRung()
    {
        // Running the tests again is a second live run of every class that ran, the ones that write included. No
        // machine gets it.
        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>().Append((LiveMachineProfile)93))
        {
            Assert.Equal(0, TripwireRetryPolicy.For(profile).MaxImplicatedReRuns);
            Assert.Equal(0, TripwireRetryPolicy.For(profile, isReRunChild: false).MaxImplicatedReRuns);
        }
    }

    [Fact]
    public void OnTheReadOnlyMachine_ADeltaThatSurvivesBothCensusesFails_WithoutAskingForAReRun()
    {
        // The source throws when it is asked which tests to run again, or to run them.
        PersistingSource source = new();

        TripwireRetryReport report = TripwireRetryLadder.Resolve(
            Verdict(SomeFailures[0]), source, TripwireRetryPolicy.For(LiveMachineProfile.Production));

        Assert.Equal(TripwireRunOutcome.Failed, report.Outcome);
        Assert.Equal(2, report.ReCensuses);
        Assert.Equal(2, source.Censuses);
        Assert.Equal(0, report.ReRuns);
        Assert.Contains("no re-run is permitted", report.Describe(), StringComparison.Ordinal);
    }

    /// <summary>A loss that every further count confirms. It refuses to run a test again.</summary>
    private sealed class PersistingSource : ITripwireRetrySource
    {
        public int Censuses { get; private set; }

        public void Wait(TimeSpan gap)
        {
        }

        public TripwireVerdict ReCensus(int attempt)
        {
            Censuses++;
            return Verdict(SomeFailures[0]);
        }

        public IReadOnlyList<string> ImplicatedBy(IReadOnlyList<TripwireFailure> persisting)
        {
            throw new InvalidOperationException("the read-only machine asked which tests to RE-RUN");
        }

        public TripwireReRunOutcome ReRun(IReadOnlyList<string> implicated, int attempt)
        {
            throw new InvalidOperationException("the read-only machine started a RE-RUN");
        }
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

    [Theory]
    [InlineData(LiveMachineProfile.Production)]
    [InlineData(LiveMachineProfile.Portable)]
    public void AReRunChildKeepsItsCensusesAndLosesItsReRun(LiveMachineProfile profile)
    {
        // The further counts are cheap and keep a child run from a false alarm. Running tests again would start a run
        // inside a run, without end.
        TripwireRetryPolicy parent = TripwireRetryPolicy.For(profile, isReRunChild: false);
        TripwireRetryPolicy child = TripwireRetryPolicy.For(profile, isReRunChild: true);

        Assert.Equal(0, child.MaxImplicatedReRuns);
        Assert.Equal(parent.MaxReCensuses, child.MaxReCensuses);
        Assert.Equal(parent.ReCensusGapSeconds, child.ReCensusGapSeconds);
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
        Assert.Equal(0, report.ReRuns);
        Assert.False(report.SurvivedARecensus);
        Assert.Single(report.Confirmed);
        Assert.Contains("NO RE-CENSUS IS CONFIGURED", report.Describe(), StringComparison.Ordinal);
        Assert.Contains("no re-run is permitted", report.Describe(), StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------------------------------
    // The second live run, in a process of its own.
    // ---------------------------------------------------------------------------------------

    [Theory]
    // Never started, or still running past the budget: no experiment, no answer.
    [InlineData(null, TripwireReRunMarker.Absent, TripwireReRunOutcome.Inconclusive)]
    [InlineData(null, TripwireReRunMarker.Clean, TripwireReRunOutcome.Inconclusive)]
    [InlineData(null, TripwireReRunMarker.TripwireFailed, TripwireReRunOutcome.Inconclusive)]
    // The count of the tests that ran again failed. Only this says that the tests remove mail.
    [InlineData(1, TripwireReRunMarker.TripwireFailed, TripwireReRunOutcome.Reproduced)]
    [InlineData(0, TripwireReRunMarker.TripwireFailed, TripwireReRunOutcome.Reproduced)]
    // They ran and did not come to their own count: refused before the start, or crashed. That proves nothing.
    [InlineData(1, TripwireReRunMarker.Absent, TripwireReRunOutcome.Inconclusive)]
    [InlineData(0, TripwireReRunMarker.Absent, TripwireReRunOutcome.Inconclusive)]
    // The count and the run are both clean. Only this clears the tests, and the loss is still reported.
    [InlineData(0, TripwireReRunMarker.Clean, TripwireReRunOutcome.NotReproduced)]
    // The count is clean and something else failed, so it proves nothing.
    [InlineData(1, TripwireReRunMarker.Clean, TripwireReRunOutcome.Inconclusive)]
    public void TheChildsAnswerIsReadFromItsOwnTripwire_NotFromItsExitCodeAlone(
        int? exitCode, TripwireReRunMarker marker, TripwireReRunOutcome expected)
    {
        Assert.Equal(expected, TripwireReRunDriver.Classify(exitCode, marker));
    }

    [Fact]
    public void ExactlyOneCombinationClearsADelta()
    {
        // Only NotReproduced can clear a loss, so every further way to it would be one to a pass.
        List<string> clearing = new();
        foreach (int? exitCode in new int?[] { null, 0, 1 })
        {
            foreach (TripwireReRunMarker marker in Enum.GetValues<TripwireReRunMarker>())
            {
                if (TripwireReRunDriver.Classify(exitCode, marker) == TripwireReRunOutcome.NotReproduced)
                {
                    clearing.Add(exitCode + "/" + marker);
                }
            }
        }

        Assert.Equal(new[] { "0/Clean" }, clearing);
    }

    [Theory]
    [InlineData("Clean", TripwireReRunMarker.Clean)]
    [InlineData("TripwireFailed", TripwireReRunMarker.TripwireFailed)]
    [InlineData(" TripwireFailed\r\n", TripwireReRunMarker.TripwireFailed)]
    [InlineData("clean", TripwireReRunMarker.Absent)]
    [InlineData("", TripwireReRunMarker.Absent)]
    [InlineData(null, TripwireReRunMarker.Absent)]
    [InlineData("TripwireFail", TripwireReRunMarker.Absent)]
    public void AMarkerThatIsNotOneOfTheTwoSpellings_IsNoAnswerAtAll(string? text, TripwireReRunMarker expected)
    {
        // A file that is half written or damaged is no answer, and no answer fails the run.
        Assert.Equal(expected, TripwireReRunDriver.ReadMarker(text));
        Assert.Equal(0, (int)TripwireReRunMarker.Absent);
    }

    [Fact]
    public void ThePlanRunsANEWPROCESS_WithTheSameBinariesAndNothingElse()
    {
        TripwireReRunPlan plan = TripwireReRunDriver.PlanFor(
            @"C:\dotnet\dotnet.exe", @"C:\repo\Tests.csproj", "FullyQualifiedName~A.", "Debug", @"C:\tmp\v.txt");

        Assert.Equal(@"C:\dotnet\dotnet.exe", plan.FileName);
        Assert.Equal(
            new[] { "test", @"C:\repo\Tests.csproj", "--no-build", "--filter", "FullyQualifiedName~A.", "-c", "Debug" },
            plan.Arguments);
        Assert.Equal(@"C:\tmp\v.txt", plan.MarkerPath);
    }

    [Fact]
    public void ThePlanFallsBackToDotnetOnPath_RatherThanRefusing()
    {
        // The SDK sets DOTNET_HOST_PATH for what it starts. Without it, the dotnet on the path will do.
        TripwireReRunPlan plan = TripwireReRunDriver.PlanFor(
            null, @"C:\repo\Tests.csproj", "FullyQualifiedName~A.", string.Empty, @"C:\tmp\v.txt");

        Assert.Equal("dotnet", plan.FileName);
        Assert.DoesNotContain("-c", plan.Arguments);
    }

    [Fact]
    public void ThePlanRefusesToReRunTheWholeAssembly()
    {
        // Without a filter it would run live tests that this run never ran, against real mailboxes.
        Assert.Throws<ArgumentException>(
            () => TripwireReRunDriver.PlanFor("dotnet", @"C:\repo\Tests.csproj", " ", "Debug", @"C:\tmp\v.txt"));
    }

    [Fact]
    public void ThePlanRefusesAChildThatCouldNotAnswer()
    {
        Assert.Throws<ArgumentException>(
            () => TripwireReRunDriver.PlanFor("dotnet", @"C:\repo\Tests.csproj", "F~A.", "Debug", " "));
        Assert.Throws<ArgumentException>(
            () => TripwireReRunDriver.PlanFor("dotnet", " ", "F~A.", "Debug", @"C:\tmp\v.txt"));
    }

    [Fact]
    public void TheFilterNamesTheImplicatedClasses_AndNothingElse()
    {
        // In a fixed order and each once, so that the same tests give the same command. The dot at the end keeps
        // `Ns.Alpha` from selecting `Ns.Alpha2` too.
        Assert.Equal(
            "FullyQualifiedName~Ns.Alpha.|FullyQualifiedName~Ns.Beta.",
            TripwireReRunDriver.FilterFor(new[] { "Ns.Beta", "Ns.Alpha", "Ns.Beta" }));
        Assert.Null(TripwireReRunDriver.FilterFor(Array.Empty<string>()));
        Assert.Null(TripwireReRunDriver.FilterFor(new[] { " " }));
    }

    [Fact]
    public void CollectionsAreTranslatedToRealClassesOfThisAssembly()
    {
        // The filter of a test run knows classes and no collections. They are read from the [Collection] attributes.
        IReadOnlyList<string> classes = TripwireReRunDriver.ClassesIn(
            typeof(LiveCollections).Assembly, new[] { LiveCollections.Lifecycle });

        Assert.NotEmpty(classes);
        Assert.All(classes, name => Assert.StartsWith("OutlookAI.McpServer.Tests.", name, StringComparison.Ordinal));
        Assert.Empty(TripwireReRunDriver.ClassesIn(
            typeof(LiveCollections).Assembly, new[] { "NoSuchCollection" }));

        // A collection without a class would give no answer, and nobody would see why.
        List<string> empty = LiveCollections.All
            .Where(name => TripwireReRunDriver.ClassesIn(typeof(LiveCollections).Assembly, new[] { name }).Count == 0)
            .ToList();
        Assert.Empty(empty);
    }

    [Fact]
    public void TheReRunBudgetIsSixtyMinutes()
    {
        // It may run a whole live run again, which took 26.8 minutes, with counts of its own. Too short ends a good
        // run, and too long costs nothing when it is done earlier.
        Assert.Equal(60, TripwireReRunDriver.ReRunBudgetMinutes);
        Assert.Equal(TimeSpan.FromMinutes(60), TripwireReRunDriver.ReRunBudget);
    }

    [Fact]
    public void TheMarkerVariableIsWhatMakesAProcessAChild()
    {
        // One variable says both "you are a second run" and "write your verdict here", because two could contradict
        // each other.
        Assert.Equal("OUTLOOKAI_TRIPWIRE_RERUN_MARKER", TripwireReRunDriver.MarkerVariable);

        string? was = Environment.GetEnvironmentVariable(TripwireReRunDriver.MarkerVariable);
        try
        {
            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, null);
            Assert.False(TripwireReRunDriver.IsReRunChild);
            Assert.Null(TripwireReRunDriver.MarkerPathForThisProcess());

            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, "   ");
            Assert.False(TripwireReRunDriver.IsReRunChild);

            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, @"C:\tmp\v.txt");
            Assert.True(TripwireReRunDriver.IsReRunChild);
            Assert.Equal(@"C:\tmp\v.txt", TripwireReRunDriver.MarkerPathForThisProcess());
        }
        finally
        {
            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, was);
        }
    }

    [Fact]
    public void AnOrdinaryRunWritesNoMarker_AndAChildWritesOneThatReadsBack()
    {
        string? was = Environment.GetEnvironmentVariable(TripwireReRunDriver.MarkerVariable);
        string path = Path.Combine(Path.GetTempPath(), "outlookai-tripwire-marker-test", Guid.NewGuid() + ".txt");
        try
        {
            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, null);
            TripwireReRunDriver.RecordOwnVerdict(tripwireFailed: true);
            Assert.False(File.Exists(path));

            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, path);
            TripwireReRunDriver.RecordOwnVerdict(tripwireFailed: true);
            Assert.Equal(TripwireReRunMarker.TripwireFailed, TripwireReRunDriver.ReadMarker(File.ReadAllText(path)));

            TripwireReRunDriver.RecordOwnVerdict(tripwireFailed: false);
            Assert.Equal(TripwireReRunMarker.Clean, TripwireReRunDriver.ReadMarker(File.ReadAllText(path)));
        }
        finally
        {
            Environment.SetEnvironmentVariable(TripwireReRunDriver.MarkerVariable, was);
            try
            {
                Directory.Delete(Path.GetDirectoryName(path)!, recursive: true);
            }
            catch (DirectoryNotFoundException)
            {
            }
        }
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
    public void TheLiveTripwireRefusesThroughTheONEDecision_AndHasNoBranchOfItsOwn()
    {
        // Verify has to call it, and may not throw by itself: that would need a condition of its own, which no test
        // here can run.
        MethodInfo verify = Verify();

        Assert.Contains(
            IlReader.CalleesOf(verify),
            called => called.DeclaringType == typeof(TripwireRunVerdict)
                && called.Name == nameof(TripwireRunVerdict.Enforce));
        Assert.Contains(
            IlReader.CalleesOf(verify),
            called => called.DeclaringType == typeof(TripwireRunVerdict)
                && called.Name == nameof(TripwireRunVerdict.RefusalFor));
        Assert.DoesNotContain(
            IlReader.CalleesOf(verify),
            called => called.DeclaringType == typeof(InvalidOperationException) && called.IsConstructor);
    }

    [Fact]
    public void TheChildIsMarkedAsAChild_WhichIsWhatStopsTheLadderRecursing()
    {
        // A child that is not told it is one would run tests again itself, and so on. No test here starts a process, so
        // the variables come from a function of their own, and the launch is read for the call to it.
        TripwireReRunPlan plan = TripwireReRunDriver.PlanFor(
            "dotnet", @"C:\repo\Tests.csproj", "FullyQualifiedName~A.", "Debug", @"C:\tmp\v.txt");

        IReadOnlyDictionary<string, string> environment = TripwireReRunDriver.ChildEnvironment(plan);

        Assert.Equal(@"C:\tmp\v.txt", Assert.Contains(TripwireReRunDriver.MarkerVariable, environment));
        Assert.Single(environment);

        MethodInfo launch = typeof(TripwireReRunDriver).GetMethod(
            "Launch", BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert.Contains(
            IlReader.CalleesOf(launch),
            called => called.DeclaringType == typeof(TripwireReRunDriver)
                && called.Name == nameof(TripwireReRunDriver.ChildEnvironment));
    }

    [Fact]
    public void TheLiveTripwireTellsItsParentWhatItsOwnGuardDecided()
    {
        // Without it the run that started this one gets no answer. That fails as well, and does not say what happened.
        Assert.Contains(
            IlReader.CalleesOf(Verify()),
            called => called.DeclaringType == typeof(TripwireReRunDriver)
                && called.Name == nameof(TripwireReRunDriver.RecordOwnVerdict));
    }

    [Fact]
    public void TheLiveTripwireTakesItsBoundsFromTheMACHINE()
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

    [Fact]
    public void TheReRunRungReallyStartsANEWPROCESS()
    {
        // In this process the second run would go into fixtures that are being taken down, and write to a mailbox that
        // nothing cleans up afterwards. Both steps are read: the live source calls the driver, and the driver starts a
        // process.
        Type source = typeof(LiveStoreCountTripwire)
            .GetNestedTypes(BindingFlags.NonPublic)
            .Single(t => t.Name == "LiveRetrySource");
        MethodInfo reRun = source.GetMethod(nameof(ITripwireRetrySource.ReRun))!;

        Assert.Contains(
            IlReader.CalleesOf(reRun),
            called => called.DeclaringType == typeof(TripwireReRunDriver)
                && called.Name == nameof(TripwireReRunDriver.Run));

        MethodInfo launch = typeof(TripwireReRunDriver).GetMethod(
            "Launch", BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert.Contains(
            IlReader.CalleesOf(launch),
            called => called.DeclaringType == typeof(System.Diagnostics.Process)
                && called.Name == nameof(System.Diagnostics.Process.Start));
    }

    [Fact]
    public void TheReRunChildIsNeverKilled()
    {
        // A live run that is ended halfway leaves test mail in a real mailbox. Left alone it cleans up after itself;
        // this run stops waiting and reports that there was no answer.
        MethodInfo launch = typeof(TripwireReRunDriver).GetMethod(
            "Launch", BindingFlags.NonPublic | BindingFlags.Static)!;

        Assert.DoesNotContain(
            IlReader.CalleesOf(launch),
            called => called.DeclaringType == typeof(System.Diagnostics.Process)
                && called.Name == nameof(System.Diagnostics.Process.Kill));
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
                TripwireRetryReport.Cleared(1, 0, survivedARecensus: false, boundReached: false, SomeSteps),
            TripwireRunOutcome.PassedWithASurvivedDelta =>
                TripwireRetryReport.Cleared(2, 1, survivedARecensus: true, boundReached: true, SomeSteps),
            TripwireRunOutcome.Failed =>
                TripwireRetryReport.Confirms(SomeFailures, 2, 1, true, true, SomeSteps),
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

        public IReadOnlyList<string> ImplicatedBy(IReadOnlyList<TripwireFailure> persisting)
        {
            throw new InvalidOperationException(
                "A zero-retry policy asked which tests are implicated, which it can do nothing about.");
        }

        public TripwireReRunOutcome ReRun(IReadOnlyList<string> implicated, int attempt)
        {
            throw new InvalidOperationException("A zero-retry policy started a re-run.");
        }
    }
}
