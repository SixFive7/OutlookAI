// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The date in a filter for Outlook and in a query for Windows Search is year-first (<see cref="DaslDateLiteral"/>). Outlook
/// reads such a date by the Windows regional settings: where the day comes first it swaps day and month of an
/// <c>MM/dd/yyyy</c> date whose day is 12 or lower. A search bounded to 1-5 August would then answer about January to June,
/// and the check for new mail could look at nothing and still call itself complete.
/// <para>
/// So the tests use dates with a day of 12 or lower, the only ones that show such a mistake, and run under several cultures,
/// because a developer's own can hide it.
/// </para>
/// </summary>
public sealed class DaslDateLiteralTests
{
    /// <summary>
    /// Month first, day first, year first, the invariant culture, and one with another calendar: th-TH writes 2026 as 2569.
    /// </summary>
    private static readonly string[] CultureNames = ["en-US", "nl-NL", "de-DE", "lt-LT", "th-TH", ""];

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void DayTwelveOrLower_PinsTheExactYearFirstLiteral()
    {
        // Month-first, a Windows with the day first reads "08/05/2026" as 8 May.
        DateTime utc = new(2026, 8, 5, 7, 9, 3, DateTimeKind.Utc);

        string literal = DaslDateLiteral.FormatUtc(utc);

        Assert.Equal("2026-08-05 07:09:03", literal);
        Assert.DoesNotContain("/", literal, StringComparison.Ordinal);
        Assert.StartsWith("2026-", literal, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void EveryMonth_FirstTwelveDays_StayYearMonthDay()
    {
        for (int month = 1; month <= 12; month++)
        {
            for (int day = 1; day <= 12; day++)
            {
                DateTime utc = new(2026, month, day, 0, 0, 0, DateTimeKind.Utc);

                string literal = DaslDateLiteral.FormatUtc(utc);

                Assert.Equal(
                    string.Format(CultureInfo.InvariantCulture, "2026-{0:D2}-{1:D2} 00:00:00", month, day),
                    literal);
            }
        }
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Literal_IsIdenticalUnderEveryThreadCulture()
    {
        DateTime utc = new(2026, 8, 5, 7, 9, 3, DateTimeKind.Utc);
        const string Expected = "2026-08-05 07:09:03";

        foreach (string name in CultureNames)
        {
            RunUnderCulture(name, () => Assert.Equal(Expected, DaslDateLiteral.FormatUtc(utc)));
        }
    }

    [Fact]
    public void Format_IsYearFirstWithAFourDigitYear()
    {
        Assert.Equal("yyyy-MM-dd HH:mm:ss", DaslDateLiteral.Format);
        Assert.StartsWith("yyyy", DaslDateLiteral.Format, StringComparison.Ordinal);
        Assert.DoesNotContain("MM/dd", DaslDateLiteral.Format, StringComparison.Ordinal);
        Assert.DoesNotContain("dd/MM", DaslDateLiteral.Format, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void LocalKind_IsConvertedToUtc_UnspecifiedIsTakenAsUtc()
    {
        DateTime utc = new(2026, 8, 5, 7, 9, 3, DateTimeKind.Utc);

        // The same moment as a local time gives the same literal in every time zone, because DASL compares in UTC.
        Assert.Equal(DaslDateLiteral.FormatUtc(utc), DaslDateLiteral.FormatUtc(utc.ToLocalTime()));

        // Every caller in Core counts on this: unspecified means UTC already.
        DateTime unspecified = new(2026, 8, 5, 7, 9, 3, DateTimeKind.Unspecified);
        Assert.Equal("2026-08-05 07:09:03", DaslDateLiteral.FormatUtc(unspecified));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void DaslAndWsSqlTiers_EmitTheSameDateLiteral()
    {
        DateTime since = new(2026, 8, 5, 7, 9, 3, DateTimeKind.Utc);
        string sql = WsSqlBuilder.Build(new IndexQuery
        {
            Scope = "mapi16://{S-1-5-21-1111111111-2222222222-3333333333-1001}/alice@example.com($deadbeef)",
            ReceivedOnOrAfterUtc = since,
        });

        Assert.Contains("'" + DaslDateLiteral.FormatUtc(since) + "'", sql, StringComparison.Ordinal);
    }

    private static void RunUnderCulture(string name, Action assert)
    {
        CultureInfo previousCulture = CultureInfo.CurrentCulture;
        CultureInfo previousUiCulture = CultureInfo.CurrentUICulture;
        try
        {
            CultureInfo culture = name.Length == 0 ? CultureInfo.InvariantCulture : new CultureInfo(name);
            CultureInfo.CurrentCulture = culture;
            CultureInfo.CurrentUICulture = culture;
            assert();
        }
        finally
        {
            CultureInfo.CurrentCulture = previousCulture;
            CultureInfo.CurrentUICulture = previousUiCulture;
        }
    }
}
