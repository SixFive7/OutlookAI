// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds what every life span measured with <see cref="MonotonicClock"/> rests on: a reading never goes back, whatever
/// the system's clock does (a time correction, a change by the user, a VM that resumes from a snapshot).
/// <para>
/// A test may not move the machine's clock to show that. So it holds what makes a jump impossible: a reading is made from
/// a stopwatch and from fields that never change, and does not ask the system's clock.
/// </para>
/// <para>
/// A reading is also a real UTC time, and not the time the process has run, so it fits wherever a
/// <see cref="DateTime"/> is expected.
/// </para>
/// </summary>
public sealed class MonotonicClockTests
{
    /// <summary>
    /// How far a reading may be from the system's clock. It drifts by every correction that clock got since the first
    /// reading. A minute is more than a healthy machine needs, and little enough to show that the value is the time of
    /// day.
    /// </summary>
    private static readonly TimeSpan AnchorDriftAllowance = TimeSpan.FromMinutes(1);

    [Fact]
    public void TwoReadingsNeverGoBackwards()
    {
        // Equal is allowed: a DateTime counts in steps of 100 ns, and two readings can fall in one.
        DateTime previous = MonotonicClock.UtcNow;
        for (int i = 0; i < 200_000; i++)
        {
            DateTime current = MonotonicClock.UtcNow;
            if (current < previous)
            {
                // Made only on failure: 200,000 messages would cost more than the loop.
                Assert.Fail($"reading {i} went backwards: {current:O} after {previous:O}");
            }

            previous = current;
        }
    }

    [Fact]
    public void ReadingsFromSeveralThreadsAtOnce_AreStillNeverBackwardsWithinAThread()
    {
        // Both fields are read without a lock. That is safe because neither is written after the start.
        Exception? failure = null;
        Thread[] threads = new Thread[4];
        for (int t = 0; t < threads.Length; t++)
        {
            threads[t] = new Thread(() =>
            {
                try
                {
                    DateTime previous = MonotonicClock.UtcNow;
                    for (int i = 0; i < 50_000; i++)
                    {
                        DateTime current = MonotonicClock.UtcNow;
                        if (current < previous)
                        {
                            Assert.Fail($"went backwards: {current:O} after {previous:O}");
                        }

                        previous = current;
                    }
                }
                catch (Exception ex)
                {
                    Interlocked.CompareExchange(ref failure, ex, null);
                }
            });
            threads[t].Start();
        }

        foreach (Thread thread in threads)
        {
            thread.Join();
        }

        Assert.Null(failure);
    }

    [Fact]
    public void AReadingIsAUtcInstant_NotProcessUptime()
    {
        // The stopwatch alone would read as the year 1.
        DateTime reading = MonotonicClock.UtcNow;

        Assert.Equal(DateTimeKind.Utc, reading.Kind);
        Assert.True(
            (reading - DateTime.UtcNow).Duration() < AnchorDriftAllowance,
            $"anchored reading {reading:O} is not near the system clock {DateTime.UtcNow:O}");
    }

    [Fact]
    public void AReading_IsMadeFromTheStopwatch_AndNeverReadsTheSystemsClock()
    {
        // Read from the compiled code: the other way to prove it is to move the machine's clock, which a test may not do.
        // A reading of the system's clock would pass every other test here.
        MethodInfo reading = typeof(MonotonicClock).GetProperty(nameof(MonotonicClock.UtcNow))!.GetMethod!;

        Assert.True(IlReader.Calls(reading, typeof(Stopwatch), "get_Elapsed"));
        Assert.False(IlReader.Calls(reading, typeof(DateTime), "get_UtcNow"));
        Assert.DoesNotContain(typeof(MonotonicClock).GetFields(BindingFlags.NonPublic | BindingFlags.Static), f => !f.IsInitOnly);
    }

    [Fact]
    public void ADifferenceBetweenTwoReadings_MeasuresTheSameElapsedTimeAStopwatchDoes()
    {
        // What every caller uses is the difference. It is compared with a stopwatch of its own and not with the 60 ms,
        // because a busy machine sleeps longer.
        Stopwatch independent = Stopwatch.StartNew();
        DateTime start = MonotonicClock.UtcNow;
        Thread.Sleep(60);
        DateTime end = MonotonicClock.UtcNow;
        independent.Stop();

        TimeSpan measured = end - start;
        Assert.True(measured > TimeSpan.Zero, "no time passed across a 60 ms sleep");
        Assert.InRange(
            (measured - independent.Elapsed).Duration(),
            TimeSpan.Zero,
            TimeSpan.FromMilliseconds(50));
    }
}
