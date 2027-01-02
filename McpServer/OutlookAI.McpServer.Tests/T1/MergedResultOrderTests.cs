// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The order the caller asked for holds for the list that the caller gets, and not only for the question to the index.
/// New mail that the index does not hold yet is added to the index's hits, and the whole is sorted again.
/// <para>
/// No MCP tool asks for the order by size, so nobody would see it break.
/// </para>
/// </summary>
public sealed class MergedResultOrderTests
{
    private static readonly DateTime Noon = new DateTime(2026, 08, 18, 12, 00, 00, DateTimeKind.Utc);

    [Fact]
    public void ASizeOrderedSearch_IsNotReSortedByDate()
    {
        // The biggest mail is the oldest one here, so a list that comes back newest first is not in the order asked for.
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("newest-and-smallest", Noon, 1_000),
            Hit("middle", Noon.AddHours(-1), 50_000),
            Hit("oldest-and-biggest", Noon.AddDays(-30), 9_000_000),
        };

        MailService.SortForOrder(summaries, bySizeDescending: true);

        Assert.Equal(
            new[] { "oldest-and-biggest", "middle", "newest-and-smallest" },
            summaries.Select(h => h.Id).ToArray());
    }

    [Fact]
    public void ADateOrderedSearch_IsUnchanged()
    {
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("older", Noon.AddHours(-2), 9_000_000),
            Hit("newest", Noon, 10),
            Hit("middle", Noon.AddHours(-1), 500),
        };

        MailService.SortForOrder(summaries, bySizeDescending: false);

        Assert.Equal(new[] { "newest", "middle", "older" }, summaries.Select(h => h.Id).ToArray());
    }

    [Fact]
    public void AHitWithNoSize_SortsLastRatherThanFirst()
    {
        // A new mail can come without a size. That is not a mail of zero bytes, so it sorts last.
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("unmeasured", Noon, null),
            Hit("small", Noon.AddHours(-1), 10),
            Hit("big", Noon.AddHours(-2), 90_000),
        };

        MailService.SortForOrder(summaries, bySizeDescending: true);

        Assert.Equal(new[] { "big", "small", "unmeasured" }, summaries.Select(h => h.Id).ToArray());
    }

    [Fact]
    public void EquallyLargeHits_FallBackToDate()
    {
        // List.Sort is not stable, so without this two mails of one size could change places between two runs of a
        // search.
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("older-tie", Noon.AddDays(-1), 42_000),
            Hit("newer-tie", Noon, 42_000),
        };

        MailService.SortForOrder(summaries, bySizeDescending: true);

        Assert.Equal(new[] { "newer-tie", "older-tie" }, summaries.Select(h => h.Id).ToArray());
    }

    [Fact]
    public void AHitWithNoDate_SortsLastOnTheDatePath()
    {
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("undated", null, 10),
            Hit("dated", Noon.AddYears(-5), 10),
        };

        MailService.SortForOrder(summaries, bySizeDescending: false);

        Assert.Equal(new[] { "dated", "undated" }, summaries.Select(h => h.Id).ToArray());
    }

    private static HitSummary Hit(string id, DateTime? receivedUtc, long? sizeBytes)
    {
        return new HitSummary
        {
            Id = id,
            Subject = id,
            ReceivedUtc = receivedUtc,
            SizeBytes = sizeBytes,
        };
    }
}
