using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

using static OutlookAI.McpServer.Tests.AliceMailbox;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the exhaustive scan says about Windows Search's index (Docs/completeness-gaps.md F6, 2026-12-15).
/// <para>
/// On a store with Instant Search the scan matches whole-word terms with <c>ci_phrasematch</c>, which Outlook
/// answers from Windows Search's index, so mail the indexer has not taken yet is not found - stream 245 saw six
/// drafts filed seconds before a scan go unfound on the indexed guest. The tool text said the mode "bypasses the
/// index", and a query of prefix terms alone, which runs as LIKE, was reported as <c>ci_phrasematch</c> with
/// whole-word matching. Whether the scan itself is to change is the owner's question 253; these pin what is said
/// meanwhile.
/// </para>
/// </summary>
public sealed class ExhaustiveContentIndexTests
{
    // ------------------------------------------------------------------ the tool's own words

    [Fact]
    public void TheExhaustiveArgument_SaysTermsGoThroughTheIndexOnAnInstantSearchStore()
    {
        string exhaustive = BudgetCompositionTests.ParameterDescription(nameof(OutlookTools.Search), "exhaustive");

        Assert.DoesNotContain("bypasses the index", exhaustive, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("index looks stale", exhaustive, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Instant Search", exhaustive, StringComparison.Ordinal);
        Assert.Contains("exhaustive.instantSearchEnabled", exhaustive, StringComparison.Ordinal);
        Assert.Contains("not indexed yet", exhaustive, StringComparison.Ordinal);
        Assert.Contains("is NOT found", exhaustive, StringComparison.Ordinal);
    }

    [Fact]
    public void TheStoreArgument_NoLongerPromisesAFullReadOfAStoreWhoseIndexIsStillBuilding()
    {
        string store = BudgetCompositionTests.ParameterDescription(nameof(OutlookTools.Search), "store_id");

        Assert.Contains("in full only while Instant Search is off", store, StringComparison.Ordinal);
        Assert.Contains("exhaustive.instantSearchEnabled=false", store, StringComparison.Ordinal);
        Assert.Contains("still building", store, StringComparison.Ordinal);
    }

    [Fact]
    public void TheStaleIndexAdvice_NoLongerSendsAgentsAroundTheIndex_ItSaysWhatTheScanCanDo()
    {
        // A very stale index is exactly when an exhaustive scan of a store with Instant Search sees no more than the
        // index does, for whole-word terms; a * term is the store's own match.
        foreach (bool storeScoped in new[] { true, false })
        {
            string advice = MailService.DescribeStaleIndex(MailService.VeryStaleAdviceMinutes + 60, storeScoped)!;

            Assert.DoesNotContain("bypasses the index", advice, StringComparison.Ordinal);
            Assert.Contains("exhaustive:true", advice, StringComparison.Ordinal);
            Assert.Contains("Instant Search", advice, StringComparison.Ordinal);
            Assert.Contains("ending in *", advice, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TheBodyScopeSentence_GivesThePropertyAsTheReason_NotABypassedIndex()
    {
        string line = MailService.DescribeExhaustiveBodyTextGap(
            new ExhaustiveInfo { BodyTextScope = FreshMerge.BodyScopePlainTextBody })!;

        Assert.DoesNotContain("bypasses the index", line, StringComparison.Ordinal);
        Assert.StartsWith("This scan matched the PLAIN-TEXT body property only, so it reads neither", line, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the LIKE advice, and why

    [Fact]
    public void TheLikeAdvice_NamesItsReason()
    {
        Assert.Contains(
            "Instant Search is disabled for this store",
            MailService.DescribeLikeTermMatching("like", instantSearchEnabled: false, new[] { "factuur" }),
            StringComparison.Ordinal);
        Assert.Contains(
            "every term ends in *",
            MailService.DescribeLikeTermMatching("like", instantSearchEnabled: true, new[] { "fact*", "huur*" }),
            StringComparison.Ordinal);
        Assert.Contains(
            "ci_phrasematch was rejected here",
            MailService.DescribeLikeTermMatching("ci_phrasematch+like", instantSearchEnabled: true, new[] { "factuur" }),
            StringComparison.Ordinal);
    }

    [Fact]
    public void TheLikeAdvice_IsAbsent_WhenNoTermWasMatchedWithLike()
    {
        // Every term through ci_phrasematch: nothing to say about LIKE.
        Assert.Null(MailService.DescribeLikeTermMatching("ci_phrasematch", instantSearchEnabled: true, new[] { "factuur" }));

        // No terms at all: no term matching ran, on either kind of store.
        Assert.Null(MailService.DescribeLikeTermMatching("like", instantSearchEnabled: false, Array.Empty<string>()));
        Assert.Null(MailService.DescribeLikeTermMatching("like", instantSearchEnabled: true, Array.Empty<string>()));
        Assert.Null(MailService.DescribeLikeTermMatching("like", instantSearchEnabled: true, null));
    }

    [Fact]
    public void APrefixQueryAlone_IsNotSaidToHaveBeenRejected()
    {
        // It used to read "ci_phrasematch was rejected here" once the label said like - which nothing rejected.
        string? advice = MailService.DescribeLikeTermMatching("like", instantSearchEnabled: true, new[] { "fact*" });

        Assert.NotNull(advice);
        Assert.DoesNotContain("rejected", advice, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the whole search, on a stand-in

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnExhaustiveSearchOfPrefixTermsAlone_ReportsSubstringMatching_AndSaysWhy()
    {
        using MailService service = Service(Index(), Sweep, _ => ScanThatRanLike());
        SearchRequest request = ExhaustiveRequest();
        request.Query = "fact*";

        SearchOutcome outcome = service.Search(request);

        Assert.Equal("like", outcome.Exhaustive!.Engine);
        Assert.Equal(FreshMerge.TermMatchSubstring, outcome.Exhaustive.TermMatch);
        Assert.Contains(outcome.Advice ?? Array.Empty<string>(), a => a.Contains("every term ends in *", StringComparison.Ordinal));
        Assert.DoesNotContain(outcome.Advice ?? Array.Empty<string>(), a => a.Contains("rejected", StringComparison.Ordinal));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnExhaustiveSearchWithoutTerms_IsToldNothingAboutTermMatching()
    {
        using MailService service = Service(Index(), Sweep, _ => ScanThatRanLike());
        SearchRequest request = ExhaustiveRequest();
        request.Query = null;

        SearchOutcome outcome = service.Search(request);

        Assert.Null(outcome.Exhaustive!.TermMatch);
        Assert.DoesNotContain(outcome.Advice ?? Array.Empty<string>(), a => a.Contains("Term matching used LIKE", StringComparison.Ordinal));
    }

    /// <summary>A scan of a store with Instant Search that ran LIKE - what a prefix-only or term-less scan reports now.</summary>
    private static ComExhaustiveResult ScanThatRanLike()
    {
        return new ComExhaustiveResult(
            new[] { Mail("EX1") }, foldersScanned: 1, foldersSkipped: 0, engine: "like",
            instantSearchEnabled: true, truncated: false, timedOut: false);
    }
}
