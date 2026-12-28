using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.AliceMailbox;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a search did and never said: WHAT text each tier matched (gap B4). Plus the last silent clamp on this surface,
/// <c>snippet_chars</c>.
/// <para>
/// B4 - <c>search_in: "body"</c> names two different bodies. The index matches
/// <c>System.Search.Contents</c>, which is the body stream PLUS attachment text; the sweep
/// reads <c>MailItem.Body</c> through Outlook, and no attachment. Only the README said so. (Gap
/// B5, that the two matched words differently, is closed: <see cref="SearchWords"/> is both's rule.)
/// </para>
/// <para>
/// Driven through the real <see cref="MailService"/> against a stand-in session and a stand-in
/// index client. No mailbox and no Windows Search index are touched.
/// </para>
/// </summary>
public sealed class TierSemanticsReportingTests
{
    // ======================================================= B4: what each tier read

    [Fact]
    public void TheTwoTiers_NameTwoDIFFERENTBodies()
    {
        // The row's whole claim in one assertion: if these ever became equal the field
        // would be noise, and if they were dropped the difference would be invisible again.
        Assert.Equal(2, new HashSet<string>(StringComparer.Ordinal)
        {
            FreshMerge.BodyScopeBodyAndAttachments,
            FreshMerge.BodyScopeItemBody,
        }.Count);
    }

    [Theory]
    [InlineData(SearchIn.Everywhere)]
    [InlineData(SearchIn.BodyOnly)]
    public void AQueryThatMatchesAgainstABody_GetsTheTiersOwnAnswer(SearchIn searchIn)
    {
        Assert.Equal(
            FreshMerge.BodyScopeItemBody,
            FreshMerge.BodyTextScope(FreshMerge.BodyScopeItemBody, searchIn, hasTerms: true));
    }

    [Fact]
    public void ASubjectOnlySearch_AndOneWithNoTermsAtAll_SayNothing()
    {
        // The question does not arise, and a field that answered it anyway would report a
        // difference that cannot have cost this search anything. Same gate as B2's
        // attachmentTextCovered, deliberately: one rule, one place.
        Assert.Null(FreshMerge.BodyTextScope(
            FreshMerge.BodyScopeItemBody, SearchIn.SubjectOnly, hasTerms: true));
        Assert.Null(FreshMerge.BodyTextScope(
            FreshMerge.BodyScopeItemBody, SearchIn.Everywhere, hasTerms: false));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnOrdinarySearch_ReportsBothTiersBodyScopes()
    {
        using MailService service = Service(Index(), Sweep);

        SearchOutcome outcome = service.Search(Request());

        Assert.Equal(FreshMerge.BodyScopeBodyAndAttachments, outcome.Index!.BodyTextScope);
        Assert.Equal(FreshMerge.BodyScopeItemBody, outcome.Sweep!.BodyTextScope);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASubjectOnlySearch_CarriesNeither()
    {
        using MailService service = Service(Index(), Sweep);

        SearchRequest request = Request();
        request.SearchIn = SearchIn.SubjectOnly;
        SearchOutcome outcome = service.Search(request);

        Assert.Null(outcome.Index!.BodyTextScope);
        Assert.Null(outcome.Sweep!.BodyTextScope);
    }

    // ======================================================= a sweep that covered its scope

    [Fact]
    public void ALiveSweepThatCoveredItsScope_IsStillFullyLive()
    {
        // The cry-wolf guard: a code that is raised here devalues every other one.
        SweepInfo sweep = new SweepInfo { Performed = true, FoldersSwept = 4 };

        Assert.Null(FreshMerge.DescribeCoverageGaps(sweep));
        Assert.Equal(FreshMerge.FreshnessLive, FreshMerge.ClassifyFreshness(sweep));
    }

    // ============================================== the last silent clamp on this surface

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASnippetLengthAboveTheCap_IsReported()
    {
        using MailService service = Service(Index(), Sweep);

        SearchRequest request = Request();
        request.SnippetChars = 5000;
        SearchOutcome outcome = service.Search(request);

        Assert.Contains(
            outcome.Advice!,
            a => a.Contains("snippet_chars=5000 was reduced to 1000", StringComparison.Ordinal));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ANegativeSnippetLength_IsReportedToo_BecauseItTurnsSnippetsOff()
    {
        using MailService service = Service(Index(), Sweep);

        SearchRequest request = Request();
        request.SnippetChars = -20;
        SearchOutcome outcome = service.Search(request);

        Assert.Contains(
            outcome.Advice!,
            a => a.Contains("snippet_chars=-20 was raised to 0", StringComparison.Ordinal));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ASnippetLengthInsideTheRange_SaysNothing()
    {
        using MailService service = Service(Index(), Sweep);

        SearchRequest request = Request();
        request.SnippetChars = 200;
        SearchOutcome outcome = service.Search(request);

        Assert.DoesNotContain(
            outcome.Advice ?? Array.Empty<string>(),
            a => a.Contains("snippet_chars", StringComparison.Ordinal));
    }

    // =============================================================== fixtures

    private static SearchRequest Request()
    {
        return new SearchRequest { Query = "test", Top = 25, SnippetChars = 0 };
    }

    private static SearchRequest ScopedRequest()
    {
        return new SearchRequest { Query = "test", StoreId = TestFolders.StoreId(Store), Top = 25, SnippetChars = 0 };
    }
}
