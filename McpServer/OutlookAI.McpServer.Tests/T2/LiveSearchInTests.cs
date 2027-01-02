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
/// Where a search looks: a word in the subject is found by default (<see cref="SearchIn.Everywhere"/>), and a search
/// can be kept to the subject or to the body.
/// <para>
/// The first tests use mails whose word stands in the subject alone; the live-test settings say which. Windows Search
/// keeps the subject out of <c>System.Search.Contents</c>, so a question that names no column finds none of them. How
/// many must be found comes from a search of the same folder by sender, so that the tests go on working when the folder
/// changes.
/// </para>
/// <para>
/// The others take their words from the hub as Outlook gives it, and hold the index and the whole search to the same
/// answer. Nothing is written, and only counts and times are printed.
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

    // ------------------------------------------------ a word in the subject alone, in the index

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void Sf6DiscoveryCase_IndexTier_SubjectOnlyPopulationIsFoundByDefaultScope()
    {
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = ResolveProbeFolderScope(index);

        // What to expect, without the word: the same mails by their sender, which is a column of its own.
        int expected = CountRows(index, scope, words: null, SearchInValues.Default, Probe.SenderFragment);
        Assert.True(expected > 0, "the index holds no mail of the probe's sender, so there is nothing to compare with: see 'subjectOnlyProbe' in the live-test settings");

        int byDefaultScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.Everywhere, from: null);
        int bySubjectScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.SubjectOnly, from: null);
        int byBodyScope = CountRows(index, scope, Probe.SubjectTerm, SearchIn.BodyOnly, from: null);

        _output.WriteLine($"expected(from:)={expected} default={byDefaultScope} subject={bySubjectScope} body={byBodyScope}");

        Assert.True(byDefaultScope > 0, "the default search_in scope found none of the mails that have the word in their subject alone");
        Assert.Equal(expected, byDefaultScope);
        Assert.Equal(byDefaultScope, bySubjectScope);

        // The index keeps no subject with the body.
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

    // ------------------------------------------------ a word in the subject alone, through the search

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

        Assert.True(byDefault.Hits.Count > 0, "the search tool found none of the mails that have the word in their subject alone");
        Assert.Equal(byDefault.Hits.Count, bySubject.Hits.Count);
        Assert.Empty(byBody.Hits);
    }

    // ------------------------------------------------ the time a look at all 17 properties takes

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void IndexTier_LookingEverywhere_StaysAsFastAsOneColumn()
    {
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string probeScope = ResolveProbeFolderScope(index);

        // The search of one store is timed on the largest one the index holds (T1/LatencyTargetTests holds it there):
        // on a small one two seconds are met whatever the query does. The search of one folder is timed on the folder
        // of the mails above.
        (IReadOnlyList<LiveStoreSize> sizes, string largest) = LiveLatencyTarget.Measure(_fixture.Settings);
        _output.WriteLine(LiveLatencyTarget.Describe(sizes, largest));
        StoreScopeInfo timedStore = LiveIndexScopes.Require(index, largest);

        // The query MailService sends for an ordinary search: one more than the 25 asked for, newest first.
        (long subjectMs, long bodyMs, long everywhereMs) folder = MeasureShapes(index, probeScope, Probe.SubjectTerm);
        (long subjectMs, long bodyMs, long everywhereMs) store = MeasureShapes(index, timedStore.StorePrefix, _fixture.Settings.ProbeTerm);
        (long subjectMs, long bodyMs, long everywhereMs) allStores = MeasureShapes(index, null, _fixture.Settings.ProbeTerm);

        _output.WriteLine($"folder-scoped  subject={folder.subjectMs} body={folder.bodyMs} everywhere={folder.everywhereMs} ms");
        _output.WriteLine($"largest store  subject={store.subjectMs} body={store.bodyMs} everywhere={store.everywhereMs} ms");
        _output.WriteLine($"all stores     subject={allStores.subjectMs} body={allStores.bodyMs} everywhere={allStores.everywhereMs} ms");

        foreach ((long subjectMs, long bodyMs, long everywhereMs) measured in new[] { folder, store, allStores })
        {
            Assert.InRange(measured.everywhereMs, 0, MaxQueryMs);

            // Everywhere asks 17 columns as one group. That may cost little more than one column, and never what a scan
            // of the properties costs.
            long singleColumnBudget = Math.Max(measured.subjectMs, measured.bodyMs);
            Assert.True(
                measured.everywhereMs <= (singleColumnBudget * 3) + 250,
                $"looking everywhere took {measured.everywhereMs} ms, far above the single-column cost {singleColumnBudget} ms");
        }
    }

    // ------------------------------------------------ subject and body kept apart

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

        // The words come from Outlook's own mails: in one field, and in no mail's other field, not even inside a word.
        // The index then has to keep each word apart too before it is used, because it holds deleted items for a while,
        // so a word Outlook has in no subject can still stand in the subject of a mail that is gone.
        string subjectOnlyTerm = SelectIndexConfirmedTerm(index, hub, corpus, subjectSide: true);
        string bodyOnlyTerm = SelectIndexConfirmedTerm(index, hub, corpus, subjectSide: false);

        _output.WriteLine($"derived hub terms: subjectOnly.len={subjectOnlyTerm.Length} bodyOnly.len={bodyOnlyTerm.Length}");

        // The default looks in both, so a plain query finds either word.
        Assert.True(CountRows(index, hub.StorePrefix, subjectOnlyTerm, SearchIn.Everywhere, null, KindFilter.MailKindOnly) > 0);
        Assert.True(CountRows(index, hub.StorePrefix, bodyOnlyTerm, SearchIn.Everywhere, null, KindFilter.MailKindOnly) > 0);

        // The index and the new mails together.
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
        // The scope MailService.ResolveScope makes of a store and a folder.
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
            // Once to warm up, then the best of three: one cold run would time Windows and not the query.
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
    /// The first word from Outlook that the index keeps apart too. Fails when there is none.
    /// </summary>
    private string SelectIndexConfirmedTerm(
        IndexSearchService index, StoreScopeInfo hub, IReadOnlyList<ComWalkedItem> corpus, bool subjectSide)
    {
        IReadOnlyList<string> candidates = RankFieldExclusiveTerms(corpus, subjectSide);
        Assert.True(candidates.Count > 0,
            subjectSide ? "no hub term occurs in a subject and in no body" : "no hub term occurs in a body and in no subject");

        SearchIn ownScope = subjectSide ? SearchIn.SubjectOnly : SearchIn.BodyOnly;
        SearchIn otherScope = subjectSide ? SearchIn.BodyOnly : SearchIn.SubjectOnly;

        // Confirmed over every kind of item and not over mail alone, because that is what the search it is then used in
        // returns. The hub also holds appointments, contacts and tasks, and a word of their subjects can stand in what
        // the index keeps as their contents.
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
    /// Words that stand as a whole word in at least one subject (or body) of the hub and nowhere in the other field,
    /// not even inside another word, by how often they occur. That is stricter than the index, which goes by whole
    /// words, so that another way to cut words cannot undo the tests that look for no hit.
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
                    continue;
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
