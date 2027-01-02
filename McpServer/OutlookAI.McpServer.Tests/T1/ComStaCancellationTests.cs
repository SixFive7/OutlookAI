// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a run of the corpus tool on an STA thread is stopped, as far as that can be tested without Outlook.
/// <para>
/// The corpus tool creates and deletes items. A runner that only stopped waiting would leave a thread at work in a
/// store that its caller believes is free, and a second run would then write into the same store beside it. So a run
/// that is told to stop ends between two items, the runner waits for it, and its error says whether the thread ended
/// and how far the work got. Starting Outlook has a limit of its own, because a slow start is no hang.
/// </para>
/// <para>
/// <see cref="Stop_NotAcknowledgedWhenTheBodyNeverChecks"/> and
/// <see cref="Stop_AcknowledgedAtTheLoopBoundaryAndSaysHowFarItGot"/> belong together: one body never asks whether it
/// may go on, the other does. Without the check in <see cref="ComStaCheckpoint.Steps{T}"/> the second gets the answer
/// of the first and fails.
/// </para>
/// </summary>
public class ComStaCancellationTests
{
    /// <summary>A limit that no pause of the machine reaches, for the tests that are not about a limit.</summary>
    private static readonly TimeSpan Generous = TimeSpan.FromSeconds(30);

    /// <summary>
    /// The silence a test lets happen. One second, because the runner looks every 250 ms and the bodies below report
    /// their first steps in microseconds.
    /// </summary>
    private static readonly TimeSpan ShortSilence = TimeSpan.FromSeconds(1);

    private static ComStaBudget Budget(TimeSpan? startup, TimeSpan? work, TimeSpan? grace = null)
        => new(startup, work, grace ?? TimeSpan.FromSeconds(30));

    // ------------------------------------------------------------------ the happy path

    [Fact]
    public void Run_ReturnsWhatTheWorkReturned()
    {
        int answer = ComStaRunner.Run(
            "test operation",
            Budget(Generous, Generous),
            checkpoint =>
            {
                checkpoint.OutlookBound("Test Profile");
                int seen = 0;
                foreach (int item in checkpoint.Steps(Enumerable.Range(1, 10), "item"))
                {
                    seen += item;
                }

                return seen;
            });

        Assert.Equal(55, answer);
    }

    [Fact]
    public void Run_RunsTheWorkOnAnStaThread()
    {
        // Outlook's object model needs an STA thread, and no other test here would notice that it is missing.
        ApartmentState state = ComStaRunner.Run(
            "test operation",
            Budget(Generous, Generous),
            _ => Thread.CurrentThread.GetApartmentState());

        Assert.Equal(ApartmentState.STA, state);
    }

    [Fact]
    public void Run_SurfacesTheWorkFailureWithItsCause()
    {
        var thrown = new InvalidTimeZoneException("the store said no");
        InvalidOperationException wrapper = Assert.Throws<InvalidOperationException>(
            () => ComStaRunner.Run<int>(
                "test operation",
                Budget(Generous, Generous),
                _ => throw thrown));

        Assert.Same(thrown, wrapper.InnerException);
        Assert.Contains("test operation", wrapper.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Run_RecordsTheProfileTheRunBound()
    {
        // The corpus tool's refusals name this profile, so that somebody sees which Outlook they are about.
        string? bound = ComStaRunner.Run(
            "test operation",
            Budget(Generous, Generous),
            checkpoint =>
            {
                checkpoint.OutlookBound("Outlook Measurement Profile");
                return checkpoint.ProfileName;
            });

        Assert.Equal("Outlook Measurement Profile", bound);
    }

    // ------------------------------------------------------------------ stopping

    [Fact]
    public void Stop_AcknowledgedAtTheLoopBoundaryAndSaysHowFarItGot()
    {
        // The body writes three items and then stands in for a COM call that takes long: no step is reported
        // meanwhile, which is what the limit watches for. When the call returns, the loop does not give out a fourth
        // item.
        int written = 0;
        var stalled = new ManualResetEventSlim(false);

        ComStaTimeoutException expiry = Assert.Throws<ComStaTimeoutException>(
            () => ComStaRunner.Run(
                "corpus build",
                Budget(Generous, ShortSilence),
                checkpoint =>
                {
                    checkpoint.OutlookBound("Test Profile");
                    foreach (int item in checkpoint.Steps(Enumerable.Range(1, 1000), "build item"))
                    {
                        written++;
                        if (item == 3)
                        {
                            stalled.Set();
                            SpinUntilStopping(checkpoint);
                        }
                    }

                    return written;
                }));

        Assert.True(stalled.IsSet, "the body never reached the simulated stall");
        Assert.True(expiry.Acknowledged, expiry.Message);
        Assert.Equal(ComStaPhase.Working, expiry.Phase);

        // Three and not 1,000: the loop stopped after the item it had finished, and that is as far as the manifest
        // goes.
        Assert.Equal(3, written);
        Assert.Contains("3 'build item' step(s)", expiry.Progress, StringComparison.Ordinal);
        Assert.Contains("3 'build item' step(s)", expiry.Message, StringComparison.Ordinal);
        Assert.Contains("ACKNOWLEDGED", expiry.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("DID NOT ACKNOWLEDGE", expiry.Message, StringComparison.Ordinal);
        Assert.Contains("corpus build", expiry.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Stop_NotAcknowledgedWhenTheBodyNeverChecks()
    {
        // This body never asks whether it may go on. The runner may not call that stopped: the thread is still at
        // work in the store.
        var release = new ManualResetEventSlim(false);
        try
        {
            ComStaTimeoutException expiry = Assert.Throws<ComStaTimeoutException>(
                () => ComStaRunner.Run(
                    "corpus placement probe",
                    Budget(Generous, ShortSilence, grace: TimeSpan.FromMilliseconds(400)),
                    checkpoint =>
                    {
                        checkpoint.OutlookBound("Test Profile");
                        checkpoint.Step("placement rung");
                        release.Wait();
                        return 0;
                    }));

            Assert.False(expiry.Acknowledged, expiry.Message);
            Assert.Contains("DID NOT ACKNOWLEDGE", expiry.Message, StringComparison.Ordinal);
            Assert.Contains("STILL RUNNING", expiry.Message, StringComparison.Ordinal);
            Assert.Contains("STILL HOLDS OUTLOOK REFERENCES", expiry.Message, StringComparison.Ordinal);

            // The instruction belongs to the error: a second run now would be two writers in one store.
            Assert.Contains("Do NOT re-run", expiry.Message, StringComparison.Ordinal);
            Assert.Contains("1 'placement rung' step(s)", expiry.Message, StringComparison.Ordinal);
        }
        finally
        {
            // It is a background thread, which would go on after this test.
            release.Set();
        }
    }

    [Fact]
    public void Stop_ReportsTheBoundsAndHowToWidenThem()
    {
        var release = new ManualResetEventSlim(false);
        try
        {
            ComStaTimeoutException expiry = Assert.Throws<ComStaTimeoutException>(
                () => ComStaRunner.Run<int>(
                    "corpus scan",
                    Budget(Generous, ShortSilence, grace: TimeSpan.FromMilliseconds(400)),
                    checkpoint =>
                    {
                        checkpoint.OutlookBound("Test Profile");
                        release.Wait();
                        return 0;
                    }));

            Assert.Contains(ComStaBudget.StartupVariable, expiry.Message, StringComparison.Ordinal);
            Assert.Contains(ComStaBudget.WorkVariable, expiry.Message, StringComparison.Ordinal);
            Assert.Contains("0 removes the bound", expiry.Message, StringComparison.Ordinal);
            Assert.Contains("work silence 1s", expiry.Message, StringComparison.Ordinal);
        }
        finally
        {
            release.Set();
        }
    }

    // ------------------------------------------------------------------ the cold start

    [Fact]
    public void ColdStart_IsJudgedByItsOwnAllowanceAndSaysSo()
    {
        // A run that never reaches OutlookBound is still starting Outlook. The error says so, or somebody looks for a
        // write that hangs and had not begun.
        var release = new ManualResetEventSlim(false);
        try
        {
            ComStaTimeoutException expiry = Assert.Throws<ComStaTimeoutException>(
                () => ComStaRunner.Run<int>(
                    "corpus store facts",
                    Budget(ShortSilence, Generous, grace: TimeSpan.FromMilliseconds(400)),
                    _ =>
                    {
                        release.Wait();
                        return 0;
                    }));

            Assert.Equal(ComStaPhase.StartingOutlook, expiry.Phase);
            Assert.Contains("still starting Outlook", expiry.Message, StringComparison.Ordinal);
            Assert.Contains("never got past starting Outlook", expiry.Message, StringComparison.Ordinal);
        }
        finally
        {
            release.Set();
        }
    }

    [Fact]
    public void ColdStart_IsNotChargedToTheWorkBound()
    {
        // The start alone takes longer than the limit for the work, and the run still succeeds: the clock for the work
        // begins when Outlook has answered. BudgetedSessionProxy keeps the same rule in the product.
        TimeSpan coldStart = TimeSpan.FromMilliseconds(1200);
        TimeSpan workBound = TimeSpan.FromMilliseconds(1000);

        int answer = ComStaRunner.Run(
            "corpus store facts",
            Budget(Generous, workBound),
            checkpoint =>
            {
                Thread.Sleep(coldStart);
                checkpoint.OutlookBound("Test Profile");
                foreach (int item in checkpoint.Steps(Enumerable.Range(1, 3), "store fact"))
                {
                    _ = item;
                }

                return 42;
            });

        Assert.Equal(42, answer);
    }

    // ------------------------------------------------------------------ the checkpoint itself

    [Fact]
    public void Steps_YieldsEverythingWhileTheRunIsNotStopping()
    {
        List<int> seen = ComStaRunner.Run(
            "test operation",
            Budget(Generous, Generous),
            checkpoint =>
            {
                checkpoint.OutlookBound(null);
                return checkpoint.Steps(Enumerable.Range(1, 7), "item").ToList();
            });

        Assert.Equal(new[] { 1, 2, 3, 4, 5, 6, 7 }, seen);
    }

    [Fact]
    public void Step_AnswersYesWhileTheRunIsNotStopping()
    {
        bool mayContinue = ComStaRunner.Run(
            "test operation",
            Budget(Generous, Generous),
            checkpoint => checkpoint.Step("row") && !checkpoint.Stopping);

        Assert.True(mayContinue);
    }

    [Fact]
    public void Checkpoint_RefusesAnUnlabelledStep()
    {
        // The label tells how far a run got. Without one the error gives a bare number.
        Assert.Throws<InvalidOperationException>(
            () => ComStaRunner.Run(
                "test operation",
                Budget(Generous, Generous),
                checkpoint => checkpoint.Step("  ")));
    }

    // ------------------------------------------------------------------ the budget

    [Fact]
    public void Budget_UsesTheDocumentedDefaultsWhenNothingIsConfigured()
    {
        ComStaBudget budget = ComStaBudget.Resolve(TimeSpan.FromMinutes(10), null, null);
        Assert.Equal(ComStaBudget.DefaultStartup, budget.Startup);
        Assert.Equal(TimeSpan.FromMinutes(10), budget.Work);
        Assert.Equal(ComStaBudget.DefaultGrace, budget.Grace);

        // A shorter limit would report a slow start of Outlook as a fault.
        Assert.Equal(TimeSpan.FromMinutes(10), ComStaBudget.DefaultStartup);
        Assert.Equal(TimeSpan.FromSeconds(60), ComStaBudget.DefaultGrace);
    }

    [Fact]
    public void Budget_KeepsAnUnboundedWorkBoundUnbounded()
    {
        // A build passes null: it runs for hours with tens of thousands of items, and breaking it off half way leaves
        // a store that no manifest describes. The limit for starting Outlook still holds.
        ComStaBudget budget = ComStaBudget.Resolve(null, null, null);
        Assert.Null(budget.Work);
        Assert.Equal(ComStaBudget.DefaultStartup, budget.Startup);
    }

    [Theory]
    [InlineData("60000", 60_000)]
    [InlineData("1", 1)]
    public void Budget_TakesAConfiguredValueAsMilliseconds(string raw, int expectedMs)
    {
        ComStaBudget budget = ComStaBudget.Resolve(TimeSpan.FromMinutes(10), raw, raw);
        Assert.Equal(TimeSpan.FromMilliseconds(expectedMs), budget.Startup);
        Assert.Equal(TimeSpan.FromMilliseconds(expectedMs), budget.Work);
    }

    [Fact]
    public void Budget_ZeroMeansUnbounded()
    {
        // The way out for a machine where Outlook starts slower than the limit allows, without a new build.
        ComStaBudget budget = ComStaBudget.Resolve(TimeSpan.FromMinutes(10), "0", "0");
        Assert.Null(budget.Startup);
        Assert.Null(budget.Work);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("later")]
    [InlineData("-1")]
    [InlineData("10.5")]
    public void Budget_IgnoresAnUnusableOverrideAndKeepsTheDefault(string raw)
    {
        ComStaBudget budget = ComStaBudget.Resolve(TimeSpan.FromMinutes(3), raw, raw);
        Assert.Equal(ComStaBudget.DefaultStartup, budget.Startup);
        Assert.Equal(TimeSpan.FromMinutes(3), budget.Work);
    }

    [Theory]
    [InlineData(null, "none")]
    [InlineData(500, "0.5s")]
    [InlineData(45_000, "45s")]
    [InlineData(600_000, "10m")]
    [InlineData(90_000, "1m30s")]
    public void Budget_FormatsABoundTheWayAnOperatorReadsIt(int? milliseconds, string expected)
    {
        TimeSpan? bound = milliseconds == null ? null : TimeSpan.FromMilliseconds(milliseconds.Value);
        Assert.Equal(expected, ComStaBudget.Format(bound));
    }

    [Fact]
    public void Budget_DescribesAllThreeNumbers()
    {
        string described = new ComStaBudget(
            TimeSpan.FromMinutes(10), TimeSpan.FromMinutes(3), TimeSpan.FromSeconds(60)).Describe();
        Assert.Equal("cold start 10m, work silence 3m, grace 1m", described);
    }

    /// <summary>
    /// Stands in for a COM call that takes long: it reports nothing while it runs. It gives up after 30 s, so that a
    /// failing test does not hang the suite.
    /// </summary>
    private static void SpinUntilStopping(ComStaCheckpoint checkpoint)
    {
        DateTime giveUp = DateTime.UtcNow.AddSeconds(30);
        while (!checkpoint.Stopping && DateTime.UtcNow < giveUp)
        {
            Thread.Sleep(5);
        }
    }
}
