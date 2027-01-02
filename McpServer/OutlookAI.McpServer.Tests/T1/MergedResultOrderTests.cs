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
    public void TheNewestComesFirst()
    {
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("older", Noon.AddHours(-2), 9_000_000),
            Hit("newest", Noon, 10),
            Hit("middle", Noon.AddHours(-1), 500),
        };

        MailService.SortNewestFirst(summaries);

        Assert.Equal(new[] { "newest", "middle", "older" }, summaries.Select(h => h.Id).ToArray());
    }

    [Fact]
    public void AHitWithNoDate_ComesLast()
    {
        List<HitSummary> summaries = new List<HitSummary>
        {
            Hit("undated", null, 10),
            Hit("dated", Noon.AddYears(-5), 10),
        };

        MailService.SortNewestFirst(summaries);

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
