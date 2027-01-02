// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Keeps the waits of the live tests on a clock that only goes forward. The wall clock jumps: after a correction over
/// the network, when somebody sets the time, when a VM resumes. A jump back makes a wait longer by as much, which looks
/// like a hang; a jump forward ends a wait for mail before the mail could arrive. So a wait uses
/// <see cref="LiveWaitBudget"/>.
/// <para>
/// Only the live tests are scanned. In the product the wall clock is also read for moments, such as an audit stamp,
/// where it is the right clock. No compiler sees this rule, so the scan reads text.
/// </para>
/// </summary>
public sealed class LiveTierClockDriftTests
{
    /// <summary>
    /// The folders scanned. One that is missing is a failure: a scan that finds nothing to read proves nothing.
    /// </summary>
    private static readonly string[] ScannedDirectories = { "T2", "T3" };

    [Fact]
    public void NoLiveTierWaitMeasuresItsOwnTimeoutOnTheWallClock()
    {
        List<string> offenders = new();
        int scannedFiles = 0;

        foreach (string relative in ScannedDirectories)
        {
            string directory = Path.Combine(RepoPaths.TestProjectDir(), relative);
            Assert.True(
                Directory.Exists(directory),
                $"The clock-drift guard cannot find '{relative}'. If the live tier moved, point this test at it - "
                + "a scan with nothing to scan proves nothing.");

            foreach (string file in Directory.GetFiles(directory, "*.cs", SearchOption.AllDirectories))
            {
                scannedFiles++;
                string[] lines = File.ReadAllLines(file);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    if (IsComment(line) || !MeasuresElapsedOnTheWallClock(line))
                    {
                        continue;
                    }

                    offenders.Add($"{Path.GetFileName(file)}:{i + 1}: {line.Trim()}");
                }
            }
        }

        Assert.True(scannedFiles > 20, $"Only {scannedFiles} live-tier source files were scanned; that is too few to trust.");
        Assert.True(
            offenders.Count == 0,
            "These live-tier waits measure elapsed time on the wall clock, which jumps. Use LiveWaitBudget:"
            + Environment.NewLine + string.Join(Environment.NewLine, offenders));
    }

    [Fact]
    public void TheDetectorRecognisesTheShapeItWasWrittenFor()
    {
        // A pattern that matches nothing would let the scan pass, so it is held to lines it has to find.
        Assert.True(MeasuresElapsedOnTheWallClock("        DateTime deadline = DateTime.UtcNow + timeout;"));
        Assert.True(MeasuresElapsedOnTheWallClock("        DateTime deadline = DateTime.UtcNow.AddSeconds(180);"));
        Assert.True(MeasuresElapsedOnTheWallClock("        while (DateTime.UtcNow < deadline)"));
        Assert.True(MeasuresElapsedOnTheWallClock("            while (hitId == null && DateTime.UtcNow < deadline)"));
        Assert.True(MeasuresElapsedOnTheWallClock("        while (DateTime.UtcNow < giveUpAt)"));
        Assert.True(MeasuresElapsedOnTheWallClock("            if (DateTime.UtcNow - started > limit)"));
        Assert.True(MeasuresElapsedOnTheWallClock("        SpinWait.SpinUntil(() => found || DateTime.UtcNow > giveUpAt);"));

        // It leaves single moments alone.
        Assert.False(MeasuresElapsedOnTheWallClock("        DateTime sentUtc = DateTime.UtcNow;"));
        Assert.False(MeasuresElapsedOnTheWallClock("            $\"phase3-search-{DateTime.Now:yyyyMMdd-HHmmss}.png\");"));
        Assert.False(MeasuresElapsedOnTheWallClock("            ReceivedOnOrAfterUtc = DateTime.UtcNow.AddDays(-30),"));
        Assert.False(MeasuresElapsedOnTheWallClock("        _output.WriteLine(\"age: \" + (DateTime.UtcNow - received));"));
    }

    [Fact]
    public void ALiveWaitBudget_CountsForwardsAndRunsOut()
    {
        LiveWaitBudget spent = LiveWaitBudget.OfSeconds(0);
        Assert.False(spent.HasTimeLeft);

        LiveWaitBudget wait = LiveWaitBudget.Of(TimeSpan.FromMinutes(5));
        Assert.True(wait.HasTimeLeft);
        Assert.Equal(TimeSpan.FromMinutes(5), wait.Budget);

        TimeSpan first = wait.Elapsed;
        Thread.Sleep(2);
        Assert.True(wait.Elapsed >= first, "elapsed time must never go backwards");
        Assert.True(first >= TimeSpan.Zero, "elapsed time must never be negative");
    }

    /// <summary>A condition that compares "now", or the time since a moment, with something.</summary>
    private static readonly Regex DecidesByNow = new(@"\b(?:while|if|until|SpinUntil)\b.*\bDateTime\.(?:Utc)?Now\s*[-<>]", RegexOptions.IgnoreCase);

    /// <summary>
    /// True for a wall-clock read that measures how long something takes: a deadline made from "now", or a loop that
    /// reads "now" to decide whether to stop. A send time, a file name or the start of a window is a moment, and the
    /// wall clock is right for it.
    /// </summary>
    private static bool MeasuresElapsedOnTheWallClock(string line)
    {
        if (!line.Contains("DateTime.UtcNow", StringComparison.Ordinal)
            && !line.Contains("DateTime.Now", StringComparison.Ordinal))
        {
            return false;
        }

        return line.Contains("deadline", StringComparison.OrdinalIgnoreCase) || DecidesByNow.IsMatch(line);
    }

    private static bool IsComment(string line)
    {
        string trimmed = line.TrimStart();
        return trimmed.StartsWith("//", StringComparison.Ordinal)
            || trimmed.StartsWith("*", StringComparison.Ordinal);
    }
}
