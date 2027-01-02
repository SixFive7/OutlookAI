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
/// A test may not move the machine's clock to show that. So it holds what makes a jump impossible: the system's clock
/// is read once, into a field that never changes, and every reading is that plus a stopwatch.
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
    public void TheWallClockIsReadOnce_AndEveryReadingAfterThatIsAnchorPlusStopwatch()
    {
        // The fields are read by reflection: the other way to prove it is to move the machine's clock, which a test may
        // not do.
        FieldInfo anchor = FieldOrFail("AnchorUtc");
        FieldInfo since = FieldOrFail("SinceAnchor");

        Assert.Equal(typeof(DateTime), anchor.FieldType);
        Assert.Equal(typeof(Stopwatch), since.FieldType);
        Assert.True(anchor.IsInitOnly, "the wall-clock anchor must be readonly - a second reading is the defect");
        Assert.True(since.IsInitOnly, "the stopwatch must be readonly - restarting it would rewind every TTL");

        DateTime anchorBefore = (DateTime)anchor.GetValue(null)!;
        Stopwatch stopwatch = (Stopwatch)since.GetValue(null)!;
        Assert.Equal(DateTimeKind.Utc, anchorBefore.Kind);
        Assert.True(stopwatch.IsRunning, "the stopwatch must still be running, or readings would freeze");

        DateTime reading = MonotonicClock.UtcNow;
        TimeSpan elapsedJustAfter = stopwatch.Elapsed;

        // A reading put together from the two fields a moment later can only be ahead, and by no more than the time
        // between the two lines. A reading of the system's clock would agree here too.
        TimeSpan overshoot = (anchorBefore + elapsedJustAfter) - reading;
        Assert.InRange(overshoot, TimeSpan.Zero, TimeSpan.FromSeconds(1));

        Thread.Sleep(25);

        DateTime anchorAfter = (DateTime)anchor.GetValue(null)!;
        Assert.Equal(anchorBefore, anchorAfter);
        Assert.True(MonotonicClock.UtcNow > reading, "the reading must move even though the anchor does not");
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

    private static FieldInfo FieldOrFail(string name)
    {
        FieldInfo? field = typeof(MonotonicClock).GetField(
            name, BindingFlags.NonPublic | BindingFlags.Static);
        Assert.True(
            field != null,
            $"MonotonicClock has no static '{name}' field. If it has another name now, give it here; if a "
            + "reading is made in another way, rewrite this test: it holds that the system's clock is read once, "
            + "because a clock that jumps would end or stretch every life span.");
        return field!;
    }
}
