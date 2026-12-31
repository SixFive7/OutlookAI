// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2 live regression for the SF-6 recall bug and its D40 fix (user order 2026-07-26: a word in the
/// subject is found by default, and a search can be narrowed to the subject or the body). Since question
/// 260 the default looks in every field Outlook's own search box looks in (<see cref="SearchIn.Everywhere"/>).
/// <para>
/// The headline test is built from the discovery case itself: a real, stable population
/// whose term sits in the SUBJECT only (coordinates in the gitignored live settings,
/// S6/D13). Before the fix, <c>query=</c> could not match a single one of them because
/// the unqualified <c>CONTAINS('term')</c> predicate searches
/// <c>System.Search.Contents</c> alone; the expected count is derived LIVE in the test
/// from a <c>from:</c>-scoped query over the same folder, so a changed corpus moves the
/// expectation instead of breaking the test.
/// </para>
/// <para>
/// The scope semantics (subject-only / body-only) are then pinned across both
/// tiers - index and freshness sweep - on the tiny hub store (S2),
/// using terms derived live from its COM ground truth. Everything here is READ-ONLY: no
/// mailbox writes, no test artifacts, nothing to clean up. Logging is counts and
/// timings only (S4).
/// </para>
/// </summary>
[Collection(LiveCollections.Phase3)]
[Trait("Category", "Live")]
public sealed class LiveSearchInTests
{
    private const int MaxQueryMs = 2000;

    private readonly LivePhase3Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchInTests(LivePhase3Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private SubjectOnlyProbeSettings Probe => _fixture.Settings.SubjectOnlyProbe!;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    // ------------------------------------------------ the SF-6 discovery case (index tier)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void Sf6DiscoveryCase_IndexTier_SubjectOnlyPopulationIsFoundByDefaultScope()
    {
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = ResolveProbeFolderScope(index);

        // Independent expectation: the same population selected by sender address only -
        // a per-column CONTAINS that was never affected by the SF-6 bug (Phase-1 fact 4).
        int expected = CountRows(index, scope, words: null, SearchInValues.Default, Probe.SenderFragment);
        Assert.True(expected > 0, "the from:-derived expectation population is empty - the corpus moved");

        int byDefaultScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.Everywhere, from: null);
        int bySubjectScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.SubjectOnly, from: null);
        int byBodyScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.BodyOnly, from: null);

        _output.WriteLine($"expected(from:)={expected} default={byDefaultScope} subject={bySubjectScope} body={byBodyScope}");

        // THE regression: before D40 this was 0 while the mail sat right there.
        Assert.True(byDefaultScope > 0, "default search_in scope found none of the subject-only population (SF-6 regression)");
        Assert.Equal(expected, byDefaultScope);
        Assert.Equal(byDefaultScope, bySubjectScope);

        // ... and the reason it used to fail: the body stream carries no subject text.
        Assert.Equal(0, byBodyScope);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void Sf6DiscoveryCase_IndexTier_HalfAWordFindsTheSubjectToo()
    {
        Assert.True(Probe.SubjectTerm.Length >= 5, "probe term too short to stem");

        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = ResolveProbeFolderScope(index);
        string stem = Probe.SubjectTerm.Substring(0, Probe.SubjectTerm.Length - 2);

        int whole = CountRows(index, scope, Probe.SubjectTerm, SearchIn.Everywhere, from: null);
        int prefixed = CountRows(index, scope, stem, SearchIn.Everywhere, from: null);
        int prefixedSubject = CountRows(index, scope, stem, SearchIn.SubjectOnly, from: null);

        _output.WriteLine($"whole={whole} half(default)={prefixed} half(subject)={prefixedSubject}");
        Assert.True(prefixed >= whole, "half the word lost hits the whole word found");
        Assert.Equal(prefixed, prefixedSubject);
    }

    // ------------------------------------------------ the SF-6 discovery case (tool tier)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void Sf6DiscoveryCase_ToolTier_DefaultQueryReturnsHits_BodyScopeReturnsNone()
    {
        SearchOutcome byDefault = Service.SearchWhenReady(NewProbeRequest(SearchInValues.Default));
        SearchOutcome bySubject = Service.SearchWhenReady(NewProbeRequest(SearchIn.SubjectOnly));
        SearchOutcome byBody = Service.SearchWhenReady(NewProbeRequest(SearchIn.BodyOnly));

        _output.WriteLine(
            $"tool tier: default={byDefault.Hits.Count}(truncated={byDefault.Truncated}, {byDefault.IndexElapsedMs} ms) "
            + $"subject={bySubject.Hits.Count} body={byBody.Hits.Count}");

        Assert.True(byDefault.Hits.Count > 0, "the search tool found none of the subject-only population (SF-6 regression)");
        Assert.Equal(byDefault.Hits.Count, bySubject.Hits.Count);
        Assert.Empty(byBody.Hits);
    }

    // ------------------------------------------------ latency of the 17 properties (measured)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void IndexTier_LookingEverywhere_StaysAsFastAsOneColumn()
    {
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string probeScope = ResolveProbeFolderScope(index);

        // The STORE-scoped shape is timed on the LARGEST indexed store (decided 2026-09-24;
        // T1/LatencyTargetTests holds it there). It used to be the probe's own store - on a guest the
        // few-dozen-item hub, where a two-second bound is met by construction. The FOLDER-scoped shape
        // stays on the probe folder: it is the one folder whose subject-only population it measures.
        (IReadOnlyList<LiveStoreSize> sizes, string largest) = LiveLatencyTarget.Measure(_fixture.Settings);
        _output.WriteLine(LiveLatencyTarget.Describe(sizes, largest));
        StoreScopeInfo timedStore = LiveIndexScopes.Require(index, largest);

        // Agent-sized shape: what MailService actually emits for a default search
        // (top 25 over-fetched by one, ORDER BY DateReceived DESC).
        (long subjectMs, long bodyMs, long everywhereMs) folder = MeasureShapes(index, probeScope, Probe.SubjectTerm);
        (long subjectMs, long bodyMs, long everywhereMs) store = MeasureShapes(index, timedStore.StorePrefix, _fixture.Settings.ProbeTerm);
        (long subjectMs, long bodyMs, long everywhereMs) allStores = MeasureShapes(index, null, _fixture.Settings.ProbeTerm);

        _output.WriteLine($"folder-scoped  subject={folder.subjectMs} body={folder.bodyMs} everywhere={folder.everywhereMs} ms");
        _output.WriteLine($"largest store  subject={store.subjectMs} body={store.bodyMs} everywhere={store.everywhereMs} ms");
        _output.WriteLine($"all stores     subject={allStores.subjectMs} body={allStores.bodyMs} everywhere={allStores.everywhereMs} ms");

        foreach ((long subjectMs, long bodyMs, long everywhereMs) measured in new[] { folder, store, allStores })
        {
            Assert.InRange(measured.everywhereMs, 0, MaxQueryMs);

            // Everywhere asks 17 columns as one group; it must stay in the same league as a
            // CONTAINS over one column, not degrade into a property scan.
            long singleColumnBudget = Math.Max(measured.subjectMs, measured.bodyMs);
            Assert.True(
                measured.everywhereMs <= (singleColumnBudget * 3) + 250,
                $"looking everywhere took {measured.everywhereMs} ms, far above the single-column cost {singleColumnBudget} ms");
        }
    }

    // ------------------------------------------------ scope semantics across both tiers

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void AllTiers_SubjectOnlyAndBodyOnlyTerms_AreSeparatedConsistently()
    {
        IReadOnlyList<ComWalkedItem> corpus = _fixture.TestHubCorpus;
        Assert.True(corpus.Count > 0, "hub corpus is empty");

        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        StoreScopeInfo hub = LiveIndexScopes.Require(index, Hub);

        // Candidates come from the COM ground truth (a word in one field, absent as a
        // substring from the other across the whole store). The index then confirms the
        // separation before a term is used: the catalog outlives deleted items
        // (IncludeDeletedItems=1, Phase-2 fact 9), so a word the live walk sees in no
        // subject can still sit in a subject row of a long-gone item. Confirming here
        // keeps the cross-tier assertions below honest instead of flaky.
        string subjectOnlyTerm = SelectIndexConfirmedTerm(index, hub, corpus, subjectSide: true);
        string bodyOnlyTerm = SelectIndexConfirmedTerm(index, hub, corpus, subjectSide: false);

        _output.WriteLine($"derived hub terms: subjectOnly.len={subjectOnlyTerm.Length} bodyOnly.len={bodyOnlyTerm.Length}");

        // The default looks in both, so a plain query finds either word.
        Assert.True(CountRows(index, hub.StorePrefix, subjectOnlyTerm, SearchIn.Everywhere, null, KindFilter.MailKindOnly) > 0);
        Assert.True(CountRows(index, hub.StorePrefix, bodyOnlyTerm, SearchIn.Everywhere, null, KindFilter.MailKindOnly) > 0);

        // --- tool tier (index + freshness sweep merged, D34)
        AssertToolTierSeparation(subjectOnlyTerm, expectedInSubjectScope: true);
        AssertToolTierSeparation(bodyOnlyTerm, expectedInSubjectScope: false);
    }

    private void AssertToolTierSeparation(string term, bool expectedInSubjectScope)
    {
        int byDefault = Service.SearchWhenReady(NewHubRequest(term, SearchInValues.Default)).Hits.Count;
        int bySubject = Service.SearchWhenReady(NewHubRequest(term, SearchIn.SubjectOnly)).Hits.Count;
        int byBody = Service.SearchWhenReady(NewHubRequest(term, SearchIn.BodyOnly)).Hits.Count;

        _output.WriteLine($"tool tier: default={byDefault} subject={bySubject} body={byBody} (subjectSide={expectedInSubjectScope})");

        Assert.True(byDefault > 0, "the default scope must find a term that exists in the hub corpus");
        if (expectedInSubjectScope)
        {
            Assert.True(bySubject > 0);
            Assert.Equal(0, byBody);
        }
        else
        {
            Assert.True(byBody > 0);
            Assert.Equal(0, bySubject);
        }
    }

    // ------------------------------------------------------------------ helpers

    private SearchRequest NewProbeRequest(SearchIn searchIn) => new()
    {
        Query = Probe.SubjectTerm,
        SearchIn = searchIn,
        FolderId = LiveIds.FolderId(Service, Probe.StoreDisplayName, Probe.FolderPath),
        Top = MailService.SearchTopCap,
        SnippetChars = 0,
    };

    private SearchRequest NewHubRequest(string term, SearchIn searchIn) => new()
    {
        Query = term,
        SearchIn = searchIn,
        StoreId = LiveIds.StoreId(Service, Hub),
        IncludeAttachmentHits = false,
        Top = MailService.SearchTopCap,
        SnippetChars = 0,
    };

    private string ResolveProbeFolderScope(IndexSearchService index)
    {
        // Same shape MailService.ResolveScope builds for store + folder.
        return LiveIndexScopes.Require(index, Probe.StoreDisplayName).StorePrefix + "/0/" + Probe.FolderPath.Trim('/');
    }

    private static int CountRows(
        IndexSearchService index,
        string? scope,
        string? words,
        SearchIn searchIn,
        string? from,
        KindFilter kinds = KindFilter.MessagesAndAttachments)
    {
        return index.Search(new IndexQuery
        {
            Scope = scope,
            Words = SearchWords.Parse(words, "query"),
            SearchIn = searchIn,
            Sender = SearchWords.Parse(from, "from"),
            Kinds = kinds,
            Top = 5000,
        }).Hits.Count;
    }

    private static (long SubjectMs, long BodyMs, long EverywhereMs) MeasureShapes(
        IndexSearchService index, string? scope, string term)
    {
        long Measure(SearchIn searchIn)
        {
            // Warm the shape once, then take the best of three (the index caches nothing
            // between shapes, so a single cold sample would measure the OS, not the SQL).
            long best = long.MaxValue;
            for (int i = 0; i < 4; i++)
            {
                Stopwatch clock = Stopwatch.StartNew();
                index.Search(new IndexQuery
                {
                    Scope = scope,
                    Words = SearchWords.Parse(term, "query"),
                    SearchIn = searchIn,
                    Top = MailService.SearchTopDefault + 1,
                });
                clock.Stop();
                if (i > 0)
                {
                    best = Math.Min(best, clock.ElapsedMilliseconds);
                }
            }

            return best;
        }

        return (Measure(SearchIn.SubjectOnly), Measure(SearchIn.BodyOnly), Measure(SearchIn.Everywhere));
    }

    /// <summary>
    /// Picks the first ground-truth candidate the index also separates cleanly, and
    /// asserts along the way that the index DOES separate the two columns (the whole
    /// point of D40 - before the fix the body column was all the term predicate saw).
    /// </summary>
    private string SelectIndexConfirmedTerm(
        IndexSearchService index, StoreScopeInfo hub, IReadOnlyList<ComWalkedItem> corpus, bool subjectSide)
    {
        IReadOnlyList<string> candidates = RankFieldExclusiveTerms(corpus, subjectSide);
        Assert.True(candidates.Count > 0,
            subjectSide ? "no hub term occurs in a subject and in no body" : "no hub term occurs in a body and in no subject");

        SearchIn ownScope = subjectSide ? SearchIn.SubjectOnly : SearchIn.BodyOnly;
        SearchIn otherScope = subjectSide ? SearchIn.BodyOnly : SearchIn.SubjectOnly;

        // Confirmed over EVERY message row, not mail only - because that is what the tool tier the
        // term is then asserted on returns (gap B3 admits every item class). The hub holds undated
        // appointments, contacts and tasks since 2026-09-24, and what the index files under
        // System.Search.Contents for those is not something this test gets to assume: a corpus tag
        // word confirmed "subject-only" over mail alone could sit in a contact's contents and make
        // the tool tier's body scope find it. Confirmation over a superset can only pick a term the
        // tool tier also separates.
        foreach (string candidate in candidates)
        {
            int inOwnField = CountRows(index, hub.StorePrefix, candidate, ownScope, null, KindFilter.MessagesOnly);
            int inOtherField = CountRows(index, hub.StorePrefix, candidate, otherScope, null, KindFilter.MessagesOnly);
            if (inOwnField > 0 && inOtherField == 0)
            {
                _output.WriteLine($"index-confirmed {(subjectSide ? "subject" : "body")}-only term: own={inOwnField} other={inOtherField}");
                return candidate;
            }
        }

        Assert.Fail(
            $"the index separated none of {candidates.Count} ground-truth "
            + $"{(subjectSide ? "subject" : "body")}-exclusive hub terms into its own column");
        return string.Empty;
    }

    /// <summary>
    /// Terms that occur as a clean word in at least one subject (or body) of the hub
    /// corpus and NOWHERE AT ALL - not even as a substring - in the other field, ranked
    /// by occurrence count. That is the ground-truth definition the index/sweep/scan
    /// predicates must agree with; substring exclusion is deliberately stricter than the
    /// word breaker so the negative assertions cannot be undone by tokenization
    /// differences.
    /// </summary>
    private static IReadOnlyList<string> RankFieldExclusiveTerms(
        IReadOnlyList<ComWalkedItem> corpus, bool subjectSide)
    {
        var tokenRegex = new Regex("[A-Za-z]{4,}", RegexOptions.CultureInvariant);
        List<string> ownField = new();
        List<string> otherField = new();
        foreach (ComWalkedItem item in corpus)
        {
            ownField.Add((subjectSide ? item.Subject : item.Body) ?? string.Empty);
            otherField.Add((subjectSide ? item.Body : item.Subject) ?? string.Empty);
        }

        var candidates = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (string text in ownField)
        {
            foreach (Match match in tokenRegex.Matches(text))
            {
                string token = match.Value.ToLowerInvariant();
                if (candidates.ContainsKey(token))
                {
                    continue;
                }

                if (otherField.Any(o => o.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    continue; // present in the other field - cannot separate the scopes
                }

                Regex word = HubCorpus.WordRegex(token);
                int matches = ownField.Count(t => word.IsMatch(t));
                if (matches > 0 && HubCorpus.AllOccurrencesAreCleanWords(ownField, token))
                {
                    candidates[token] = matches;
                }
            }
        }

        return candidates
            .OrderByDescending(kv => kv.Value)
            .ThenBy(kv => kv.Key, StringComparer.Ordinal)
            .Select(kv => kv.Key)
            .ToList();
    }
}
