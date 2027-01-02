// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Data.OleDb;
using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The wait of the live test that makes a mail with attachments and asks the search index for it
/// (<c>T2/LiveAttachmentKindRecallTests</c>): how long one statement may take, what one that ran out of its time costs, and
/// what the run may say afterwards. The rule is <see cref="SeededCrawlPoll"/>, which needs no index.
/// <para>
/// On the client's own limit, <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>, one slow statement would take two
/// thirds of the wait, and the test would say that Windows Search had not taken the mail in when it had hardly been asked. So
/// a statement has a short limit, one that ran out of it is one lost poll, and only an index that answered is called late. A
/// wait that lost every poll asked nothing: a Production profile refuses it, and a Portable one says so and passes.
/// </para>
/// </summary>
public sealed class SeededCrawlPollTests
{
    // ------------------------------------------------------------------ the arithmetic

    [Fact]
    public void TheBudgetAffordsFourPollsEvenWhenEveryStatementRunsToTheBound()
    {
        // The three numbers mean something only together: a longer limit without a longer wait leaves room for one statement, and that is no poll loop.
        Assert.True(
            SeededCrawlPoll.WaitSeconds
                >= SeededCrawlPoll.MinimumWorstCasePolls
                    * (SeededCrawlPoll.StatementTimeoutSeconds + SeededCrawlPoll.PollSeconds),
            $"a {SeededCrawlPoll.WaitSeconds}s wait with a {SeededCrawlPoll.StatementTimeoutSeconds}s "
                + $"statement bound and a {SeededCrawlPoll.PollSeconds}s gap affords "
                + $"{SeededCrawlPoll.WorstCasePolls} poll(s) in the worst case, below the "
                + $"{SeededCrawlPoll.MinimumWorstCasePolls} this probe needs to be a poll loop at all");

        Assert.True(SeededCrawlPoll.WorstCasePolls >= SeededCrawlPoll.MinimumWorstCasePolls);
    }

    [Fact]
    public void TheBoundIsStrictlyNARROWERThanTheClientsOwnDefault()
    {
        // On the client's own default one slow statement takes two thirds of the wait.
        Assert.True(
            SeededCrawlPoll.StatementTimeoutSeconds < OleDbIndexClient.DefaultCommandTimeoutSeconds,
            "a bound equal to the client's own default changes nothing: one slow statement would still take most of the wait");
    }

    [Fact]
    public void NoSingleStatementMayTakeHalfTheWait()
    {
        Assert.True(SeededCrawlPoll.StatementTimeoutSeconds * 2 < SeededCrawlPoll.WaitSeconds);
    }

    // ------------------------------------------------------------------ what counts as expired

    [Fact]
    public void AStatementThatRanForItsBoundIsOneLostPoll()
    {
        Assert.True(SeededCrawlPoll.IsExpiredStatement(
            TimeSpan.FromSeconds(SeededCrawlPoll.StatementTimeoutSeconds)));

        // Longer still: the live test's stopwatch starts before the connection opens.
        Assert.True(SeededCrawlPoll.IsExpiredStatement(
            TimeSpan.FromSeconds(SeededCrawlPoll.StatementTimeoutSeconds + 4)));
    }

    [Fact]
    public void AFastProviderErrorIsAFaultAndMustReachTheTest()
    {
        // This keeps the catch from swallowing every failure: a statement that failed in a second did not run out of a limit of fifteen.
        Assert.False(SeededCrawlPoll.IsExpiredStatement(TimeSpan.FromSeconds(1)));
        Assert.False(SeededCrawlPoll.IsExpiredStatement(TimeSpan.Zero));
        Assert.False(SeededCrawlPoll.IsExpiredStatement(
            TimeSpan.FromSeconds(SeededCrawlPoll.StatementTimeoutSeconds / 2)));
    }

    [Fact]
    public void TheToleranceIsOneSecondAndTheEdgeIsPinnedBothWays()
    {
        // Slack for two clocks and a rounding, and no more.
        TimeSpan justInside = TimeSpan.FromMilliseconds(
            (SeededCrawlPoll.StatementTimeoutSeconds * 1000) - SeededCrawlPoll.BoundToleranceMs);
        TimeSpan justOutside = justInside - TimeSpan.FromMilliseconds(1);

        Assert.True(SeededCrawlPoll.IsExpiredStatement(justInside));
        Assert.False(SeededCrawlPoll.IsExpiredStatement(justOutside));
        Assert.Equal(1000, SeededCrawlPoll.BoundToleranceMs);
    }

    [Fact]
    public void TheCaughtTypeCoversWhatEitherIndexClientThrows()
    {
        // The live test takes whichever client opened. A statement that ran out of time ends in an OleDbException from OleDbIndexClient and
        // in a COMException from AdodbIndexClient.
        Assert.True(typeof(ExternalException).IsAssignableFrom(typeof(OleDbException)));
        Assert.True(typeof(ExternalException).IsAssignableFrom(typeof(COMException)));
    }

    [Theory]
    [InlineData(4, 4)]
    [InlineData(null, OleDbIndexClient.DefaultCommandTimeoutSeconds)]
    public void TheFallbackClientAppliesTheCallersBoundToo(int? asked, int applied)
    {
        // Read back from ADO itself, on a connection nobody opened. ADO's own default is 30.
        object connection = AdodbIndexClient.CreateConnection(asked);
        try
        {
            Assert.Equal(applied, (int)((dynamic)connection).CommandTimeout);
        }
        finally
        {
            Marshal.ReleaseComObject(connection);
        }
    }

    [Fact]
    public void AnAbsentBoundClassifiesNothing()
    {
        // Zero is how OLE DB says "no limit".
        Assert.False(SeededCrawlPoll.IsExpiredStatement(TimeSpan.FromHours(1), 0));
        Assert.False(SeededCrawlPoll.IsExpiredStatement(TimeSpan.FromHours(1), -5));
    }

    // ------------------------------------------------------------------ what the run says

    [Fact]
    public void RowsFoundIsTheGathererHavingCrawledIt_WhateverWasLostAlongTheWay()
    {
        Assert.Equal(SeededCrawlVerdict.Crawled, SeededCrawlPoll.Decide(attachmentRows: 3, pollsCompleted: 1));
        Assert.Equal(SeededCrawlVerdict.Crawled, SeededCrawlPoll.Decide(attachmentRows: 1, pollsCompleted: 6));
    }

    [Fact]
    public void AnAnsweredWaitWithNoRowsIsTheOnlyOutcomeEntitledToNameTheGatherer()
    {
        Assert.Equal(SeededCrawlVerdict.NotCrawled, SeededCrawlPoll.Decide(attachmentRows: 0, pollsCompleted: 6));

        string line = SeededCrawlPoll.Explain(SeededCrawlVerdict.NotCrawled, pollsCompleted: 6, pollsLost: 0);
        Assert.Contains("the gatherer had not crawled the seeded item inside the budget", line, StringComparison.Ordinal);
        Assert.DoesNotContain(SeededCrawlPoll.NothingAsked, line, StringComparison.Ordinal);
    }

    [Fact]
    public void AWaitThatLostPollsSaysTheBudgetWasNotAllTheGatherers()
    {
        // The index was asked and answered, so Windows Search is still named. But nobody may take its speed from a run that spent part of the
        // wait elsewhere.
        string line = SeededCrawlPoll.Explain(SeededCrawlVerdict.NotCrawled, pollsCompleted: 3, pollsLost: 2);

        Assert.Contains("2 of 5 poll(s)", line, StringComparison.Ordinal);
        Assert.Contains("rather than the gatherer's", line, StringComparison.Ordinal);
        Assert.Contains("ran out of its " + SeededCrawlPoll.StatementTimeoutSeconds + "s bound", line, StringComparison.Ordinal);
    }

    /// <summary>Nothing was asked, so nothing may be concluded. The line begins with the words a run's log is searched for.</summary>
    [Fact]
    public void AWaitThatCompletedNoPollAtAllProvesNothingAndSaysSo()
    {
        Assert.Equal(SeededCrawlVerdict.NothingAsked, SeededCrawlPoll.Decide(attachmentRows: 0, pollsCompleted: 0));

        string line = SeededCrawlPoll.Explain(SeededCrawlVerdict.NothingAsked, pollsCompleted: 0, pollsLost: 5);

        Assert.StartsWith(SeededCrawlPoll.NothingAsked + ":", line, StringComparison.Ordinal);
        Assert.Contains("the index was never actually asked", line, StringComparison.Ordinal);
        Assert.Contains("NOT evidence that the gatherer was slow", line, StringComparison.Ordinal);
        Assert.Contains("what ran out was the statement", line, StringComparison.Ordinal);
    }

    // ------------------------------------------- and what the run does about it, by profile

    [Fact]
    public void AProductionProfileRefusesAWaitThatAskedTheIndexNothing()
    {
        // A machine that is declared to have a working index and gets no statement through has something wrong with it, and a green test would
        // hide that.
        List<string> lines = new();

        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => SeededCrawlPoll.Report(
                HubOnlyLiveSettings.For(LiveMachineProfile.Production),
                attachmentRows: 0, pollsCompleted: 0, pollsLost: 5, lines.Add));

        // What was not established comes first: that something "is expected to exist" and was not found would read as a wait that is not reliable.
        Assert.Contains("the index was never actually asked", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("NOT evidence that the gatherer was slow", refusal.Message, StringComparison.Ordinal);

        // Then what a busy Windows Search looks like instead.
        Assert.Contains("looks the OTHER way round", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("the statements COMPLETE", refusal.Message, StringComparison.Ordinal);

        // And what to do about it.
        Assert.Contains("Windows Search service is running", refusal.Message, StringComparison.Ordinal);
        Assert.Contains(SeededCrawlPoll.Population, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Production", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Portable", refusal.Message, StringComparison.Ordinal);

        // Refused before anything is printed: no line there may read as if finding nothing were in order.
        Assert.Empty(lines);
    }

    [Fact]
    public void APortableProfileSaysSoJustAsLoudlyAndLetsTheRunContinue()
    {
        // On a machine without a working index this is simply so, and a failure would blame the machine for what it is.
        List<string> lines = new();

        SeededCrawlVerdict verdict = SeededCrawlPoll.Report(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable),
            attachmentRows: 0, pollsCompleted: 0, pollsLost: 5, lines.Add);

        Assert.Equal(SeededCrawlVerdict.NothingAsked, verdict);

        string line = Assert.Single(lines);
        Assert.StartsWith(SeededCrawlPoll.NothingAsked + ":", line, StringComparison.Ordinal);
        Assert.Contains("the index was never actually asked", line, StringComparison.Ordinal);
        Assert.Contains("looks the OTHER way round", line, StringComparison.Ordinal);
        Assert.Contains("Windows Search service is running", line, StringComparison.Ordinal);
    }

    [Fact]
    public void TheTwoProfilesCarryTheSameFindingAndDifferOnlyInWhetherTheyStopTheRun()
    {
        // One wait and the same five lost polls: refused on the one profile, and reported on the other.
        List<string> portableLines = new();
        SeededCrawlVerdict portable = SeededCrawlPoll.Report(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable),
            attachmentRows: 0, pollsCompleted: 0, pollsLost: 5, portableLines.Add);

        List<string> productionLines = new();
        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => SeededCrawlPoll.Report(
                HubOnlyLiveSettings.For(LiveMachineProfile.Production),
                attachmentRows: 0, pollsCompleted: 0, pollsLost: 5, productionLines.Add));

        Assert.Equal(SeededCrawlVerdict.NothingAsked, portable);
        Assert.Empty(productionLines);

        // Both are told the same, word for word: nobody acts on a warning that says less than the failure.
        string finding = Assert.Single(portableLines)[(SeededCrawlPoll.NothingAsked.Length + 2)..];
        Assert.StartsWith(finding, refusal.Message, StringComparison.Ordinal);
        Assert.True(
            refusal.Message.Length > finding.Length,
            "the Production refusal must add the drift sentence to the finding, not replace it");
    }

    [Fact]
    public void AProductionProfileIsNotRefusedForAWaitThatSIMPLYDidNotFindTheRow()
    {
        // An index that answered and did not have the mail yet says nothing against the machine. To refuse there would fail a run because
        // Windows Search is slow, so it is said, and not refused.
        List<string> lines = new();

        SeededCrawlVerdict verdict = SeededCrawlPoll.Report(
            HubOnlyLiveSettings.For(LiveMachineProfile.Production),
            attachmentRows: 0, pollsCompleted: 6, pollsLost: 0, lines.Add);

        Assert.Equal(SeededCrawlVerdict.NotCrawled, verdict);
        Assert.Contains("the gatherer had not crawled", Assert.Single(lines), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(LiveMachineProfile.Portable)]
    [InlineData(LiveMachineProfile.Production)]
    public void AWaitThatFoundTheRowSaysNothingAndRefusesNothingOnEitherProfile(LiveMachineProfile profile)
    {
        // However many polls were lost on the way, the mail was taken in.
        List<string> lines = new();

        Assert.Equal(
            SeededCrawlVerdict.Crawled,
            SeededCrawlPoll.Report(
                HubOnlyLiveSettings.For(profile), attachmentRows: 2, pollsCompleted: 1, pollsLost: 3, lines.Add));

        Assert.Empty(lines);
    }

    [Fact]
    public void TheSettingsAndTheSinkAreBothRequired()
    {
        Assert.Throws<ArgumentNullException>(
            () => SeededCrawlPoll.Report(null!, 0, 0, 1, _ => { }));
        Assert.Throws<ArgumentNullException>(
            () => SeededCrawlPoll.Report(HubOnlyLiveSettings.For(LiveMachineProfile.Portable), 0, 0, 1, null!));
    }

    [Fact]
    public void EveryNonCrawlOutcomeSaysAdmissionIsStillProvenElsewhere()
    {
        // The other tests of that class do not depend on this mail, and whoever reads a green run has to know what they proved.
        foreach (SeededCrawlVerdict verdict in new[] { SeededCrawlVerdict.NotCrawled, SeededCrawlVerdict.NothingAsked })
        {
            Assert.Contains(
                "Admission is proven unconditionally",
                SeededCrawlPoll.Explain(verdict, pollsCompleted: 1, pollsLost: 1),
                StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TheAccountingIsPrintedOnACleanRunToo()
    {
        // Without "0 lost" on a good run there is nothing to read "2 lost" on a bad one against.
        string clean = SeededCrawlPoll.Accounting(IndexProviderKind.OleDb, pollsCompleted: 7, pollsLost: 0);

        Assert.Contains("7 completed poll(s), 0 lost", clean, StringComparison.Ordinal);
    }

    [Fact]
    public void TheAccountingNamesTheClientThatAsked()
    {
        // That System.Data.OleDb did not work on a machine is worth seeing by itself.
        string fallback = SeededCrawlPoll.Accounting(IndexProviderKind.AdodbCom, pollsCompleted: 2, pollsLost: 0);

        Assert.Contains("AdodbCom", fallback, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the call site

    [Fact]
    public void TheLiveProbeStillPassesTheBoundAndStillCatchesNarrowly()
    {
        // Without its third argument ExecuteRows goes back to the client's own limit, and compiles. So does a catch of every exception, which
        // would make a quiet lost poll of each failure of the index.
        string source = LiveProbeSource();

        Assert.Contains(
            "client.ExecuteRows(sql, 200, SeededCrawlPoll.StatementTimeoutSeconds)", source, StringComparison.Ordinal);
        Assert.Contains(
            "catch (ExternalException) when (SeededCrawlPoll.IsExpiredStatement(statement.Elapsed))", source, StringComparison.Ordinal);
        Assert.DoesNotContain("catch (Exception", source, StringComparison.Ordinal);

        // And the numbers are not written a second time beside the call.
        Assert.DoesNotContain("SeededCrawlWaitSeconds = ", source, StringComparison.Ordinal);
        Assert.DoesNotContain("SeededCrawlPollSeconds = ", source, StringComparison.Ordinal);
    }

    [Fact]
    public void TheLiveProbeGoesThroughReportRatherThanRoundIt()
    {
        // Only Report reads the machine's profile. Decide and Explain, called side by side, would compile and print the same line, and a wait
        // that asked nothing would pass on every machine.
        string source = LiveProbeSource();

        Assert.Contains(
            "_fixture.Settings, attachmentRows.Count, pollsCompleted, pollsLost, _output.WriteLine)",
            source,
            StringComparison.Ordinal);
        Assert.Contains("SeededCrawlPoll.Report(", source, StringComparison.Ordinal);
        Assert.DoesNotContain("SeededCrawlPoll.Decide(", source, StringComparison.Ordinal);
        Assert.DoesNotContain("SeededCrawlPoll.Explain(", source, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ helpers

    private static string LiveProbeSource()
    {
        return SourceText.LiveSource("LiveAttachmentKindRecallTests");
    }
}
