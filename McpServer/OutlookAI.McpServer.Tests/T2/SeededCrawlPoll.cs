// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the wait for a new mail to reach the search index showed.</summary>
public enum SeededCrawlVerdict
{
    /// <summary>The index had the mail in time.</summary>
    Crawled = 0,

    /// <summary>The index answered at least once and did not have the mail. Only this says something about the indexer.</summary>
    NotCrawled = 1,

    /// <summary>No question was answered in time, so nothing is known about the indexer.</summary>
    NothingAsked = 2,
}

/// <summary>
/// How <c>LiveAttachmentKindRecallTests</c> waits until Windows Search has taken in the mail it just made, and what it may say of
/// that wait: the limits, and the rules for reading it.
/// <para>
/// The test asks the index again and again. A question that runs out of its limit counts as one lost poll, like an answer
/// without the mail. Any other error fails the test: only an <see cref="ExternalException"/> counts, and only when the question
/// ran for its whole limit first, because a fault that is swallowed would be reported as a slow indexer. That type is the
/// nearest one that the two index clients share: <see cref="OleDbIndexClient"/> throws <c>OleDbException</c> and
/// <see cref="AdodbIndexClient"/> <c>COMException</c>.
/// </para>
/// <para>
/// When polls were lost, the indexer had less time than the wait lasted, and when all were lost the index was never asked. So
/// <see cref="Decide"/> tells the three outcomes apart and <see cref="Explain"/> words each one. When all were lost,
/// <see cref="Report"/> refuses the run on a Production profile, and elsewhere says so and lets the test pass, as
/// <see cref="LivePopulationCoverage"/> does.
/// </para>
/// <para>
/// It takes counts, times and the settings' profile and gives texts, so T1 tests every branch without a search index.
/// </para>
/// </summary>
public static class SeededCrawlPoll
{
    /// <summary>
    /// How long the test waits at most for the index to have the mail. How fast the indexer is, is the machine's business: the test
    /// reports it and does not fail on it.
    /// </summary>
    public const int WaitSeconds = 90;

    /// <summary>The pause between two questions.</summary>
    public const int PollSeconds = 5;

    /// <summary>
    /// The limit for one question (<see cref="IIndexClient.ExecuteRows"/>), far below
    /// <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>: a search of the product has one question and must wait for
    /// its answer, and here a lost one is followed by the next 5 seconds later. When every question runs to this limit, the
    /// wait still has room for <see cref="MinimumWorstCasePolls"/>, and
    /// <c>TheBudgetAffordsFourPollsEvenWhenEveryStatementRunsToTheBound</c> keeps the numbers together.
    /// </summary>
    public const int StatementTimeoutSeconds = 15;

    /// <summary>
    /// How many questions the wait must have room for when every one of them runs to its limit. With room for one, it would not
    /// be a loop.
    /// </summary>
    public const int MinimumWorstCasePolls = 4;

    /// <summary>
    /// How much earlier than its limit a question may stop and still count as having run out of it. The caller's clock starts
    /// before <c>ExecuteRows</c> opens its connection, so it normally shows more than the limit; this is room for two clocks
    /// that differ.
    /// </summary>
    public const int BoundToleranceMs = 1000;

    /// <summary>The phrase to search a run's log for when the index was never asked.</summary>
    public const string NothingAsked = "PROVED NOTHING";

    /// <summary>
    /// What the refusal says was expected on a Production profile
    /// (<see cref="LiveTestSettings.RequireProductionPopulation"/> puts "is expected to exist" behind it).
    /// </summary>
    public const string Population = "a search index that answers at least one of the seeded probe's polls";

    /// <summary>The end of every text but the good one: what this test proves without the index having the mail.</summary>
    private const string Admission = "Admission is proven unconditionally by the corpus tests in "
        + "this class, which do not depend on this seed.";

    /// <summary>
    /// How many questions <see cref="WaitSeconds"/> has room for when every one runs to its limit and every pause is a full
    /// one.
    /// </summary>
    public static int WorstCasePolls => WaitSeconds / (StatementTimeoutSeconds + PollSeconds);

    /// <summary>
    /// True when a question that failed had run out of its limit, which makes it a lost poll and no fault. The time decides,
    /// not the provider's error code: a list of codes with one too many would hide real faults.
    /// </summary>
    /// <param name="statementRan">How long it ran before it failed.</param>
    /// <param name="boundSeconds">The limit it was given.</param>
    public static bool IsExpiredStatement(TimeSpan statementRan, int boundSeconds = StatementTimeoutSeconds)
    {
        if (boundSeconds <= 0)
        {
            return false;
        }

        return statementRan.TotalMilliseconds >= ((long)boundSeconds * 1000) - BoundToleranceMs;
    }

    /// <summary>
    /// What the wait showed, from what came back and how many questions were answered. Not from the time: a wait whose every
    /// question ran out of its limit asked the index nothing, however long it lasted.
    /// </summary>
    /// <param name="attachmentRows">How many rows of attachments the last answer held.</param>
    /// <param name="pollsCompleted">How many questions were answered, also those without a row.</param>
    public static SeededCrawlVerdict Decide(int attachmentRows, int pollsCompleted)
    {
        if (attachmentRows > 0)
        {
            return SeededCrawlVerdict.Crawled;
        }

        return pollsCompleted > 0 ? SeededCrawlVerdict.NotCrawled : SeededCrawlVerdict.NothingAsked;
    }

    /// <summary>
    /// The counts behind the test's summary line, in every run. Without "0 lost" the other lines could not be read.
    /// </summary>
    /// <param name="provider">The index client the test used.</param>
    /// <param name="pollsCompleted">How many questions were answered.</param>
    /// <param name="pollsLost">How many ran out of their limit.</param>
    public static string Accounting(IndexProviderKind provider, int pollsCompleted, int pollsLost)
    {
        return pollsCompleted + " completed poll(s), " + pollsLost + " lost to the "
            + StatementTimeoutSeconds + "s statement bound (provider=" + provider + ")";
    }

    /// <summary>
    /// What the run says when no attachment was found: one text for each verdict, and the indexer is named only where it is the
    /// cause.
    /// </summary>
    /// <param name="verdict">From <see cref="Decide"/>.</param>
    /// <param name="pollsCompleted">How many questions were answered.</param>
    /// <param name="pollsLost">How many ran out of their limit.</param>
    public static string Explain(SeededCrawlVerdict verdict, int pollsCompleted, int pollsLost)
    {
        switch (verdict)
        {
            case SeededCrawlVerdict.Crawled:
                return "the gatherer crawled the seeded item inside the budget after " + pollsCompleted
                    + " completed poll(s).";

            case SeededCrawlVerdict.NotCrawled when pollsLost == 0:
                return "the gatherer had not crawled the seeded item inside the budget - the index "
                    + "answered all " + pollsCompleted + " poll(s) and did not have it. " + Admission;

            case SeededCrawlVerdict.NotCrawled:
                return "the gatherer had not crawled the seeded item in what was LEFT of the budget: "
                    + pollsLost + " of " + (pollsCompleted + pollsLost) + " poll(s) ended in a statement "
                    + "that ran out of its " + StatementTimeoutSeconds + "s bound, so part of this wait "
                    + "was the search client's rather than the gatherer's. Read the crawl latency off a "
                    + "run with no lost polls, not off this one. " + Admission;

            default:
                // The phrase to search for stands here alone. The refusal on a Production profile does not repeat it, because
                // that is a failure and no announcement.
                return NothingAsked + ": " + NothingAskedFinding(pollsLost);
        }
    }

    /// <summary>
    /// Decides what the wait showed, says it, and when it showed nothing refuses the run on a Production profile. The live test
    /// has to get its verdict here: <see cref="Decide"/> and <see cref="Explain"/> alone would let it pass having shown
    /// nothing, and <c>TheLiveProbeGoesThroughReportRatherThanRoundIt</c> reads in the source that it does.
    /// </summary>
    /// <param name="settings">The machine's live-test settings; only the profile is read.</param>
    /// <param name="attachmentRows">How many rows of attachments the last answer held.</param>
    /// <param name="pollsCompleted">How many questions were answered, also those without a row.</param>
    /// <param name="pollsLost">How many ran out of their limit.</param>
    /// <param name="report">Where the line goes, normally <c>ITestOutputHelper.WriteLine</c>.</param>
    /// <returns>
    /// The verdict. <see cref="SeededCrawlVerdict.NothingAsked"/> comes back only where the profile is not Production, and
    /// after the run has said so.
    /// </returns>
    public static SeededCrawlVerdict Report(
        LiveTestSettings settings,
        int attachmentRows,
        int pollsCompleted,
        int pollsLost,
        Action<string> report)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);

        SeededCrawlVerdict verdict = Decide(attachmentRows, pollsCompleted);
        if (verdict == SeededCrawlVerdict.Crawled)
        {
            return verdict;
        }

        if (verdict == SeededCrawlVerdict.NotCrawled)
        {
            // The index answered and did not have the mail: the indexer is slow here. That is the machine's property and not the
            // product's, so it is said and no run is refused over it.
            report(Explain(verdict, pollsCompleted, pollsLost));
            return verdict;
        }

        // The refusal comes before the line, as in LivePopulationCoverage.Require: on a Production profile nothing may read as an
        // outcome that is fine.
        RefuseOnProduction(settings, pollsLost);
        report(Explain(verdict, pollsCompleted, pollsLost));
        return verdict;
    }

    /// <summary>
    /// Throws on a Production profile. <see cref="LiveTestSettings.RequireProductionPopulation"/> decides that, so that one
    /// place says which machines it stops. Its own text says only that something expected is not there, which reads like a slow
    /// indexer; this puts in front of it that the index was never asked.
    /// </summary>
    private static void RefuseOnProduction(LiveTestSettings settings, int pollsLost)
    {
        try
        {
            settings.RequireProductionPopulation(Population);
        }
        catch (InvalidOperationException refusal)
        {
            throw new InvalidOperationException(
                NothingAskedFinding(pollsLost) + " " + refusal.Message, refusal);
        }
    }

    /// <summary>What was found, without a label and without what to do next, so that both profiles can say it.</summary>
    private static string NothingAskedFinding(int pollsLost)
    {
        return "not one of the " + pollsLost + " poll(s) completed - every statement ran out of its "
            + StatementTimeoutSeconds + "s bound, so the index was never actually asked whether it "
            + "had the seeded item. This is NOT evidence that the gatherer was slow: what ran out "
            + "was the statement. A gatherer that really is saturated looks the OTHER way round - "
            + "the statements COMPLETE, one after another, and keep coming back without the row, "
            + "which this probe reports as the gatherer not having crawled the seeded item inside "
            + "the budget. So nothing at all was established here about the crawl: treat that half "
            + "of this test as not having run, check that the Windows Search service is running and "
            + "answering on this machine, and re-run. Until one statement gets through, this probe "
            + "measures the search client and not the gatherer. " + Admission;
    }
}
