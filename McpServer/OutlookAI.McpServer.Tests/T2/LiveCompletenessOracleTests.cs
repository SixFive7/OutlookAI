// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A search of the index finds what the mailbox holds. The test reads every mail of the small test mailbox through Outlook,
/// takes at least three words from them, and compares the mails that hold each word with the ones the index gives. Nothing
/// but the test mailbox is read, and the output holds single words, counts and ids.
/// <para>
/// A hit is compared by the EntryID of its mail in Outlook, which <see cref="HitLocator"/> finds: the id that the index has
/// does not open in a cached Exchange mailbox.
/// </para>
/// <para>
/// Subject and text are asked one after the other, because the test does not read names, addresses and attachments, which a
/// search also looks in. The words are ones that always stand by themselves in the mails, so that the test and the index
/// split the text alike. Drafts and other items without a received time are left out on both sides.
/// </para>
/// <para>
/// A mail that the index misses has to be newer than the newest mail the index has. Two differences the other way are
/// allowed, for a few rows: an entry of a mail that is gone, which the index can keep for weeks, and a mail of the test
/// mailbox whose word stands only in what the index reads besides its plain text, such as a link, a picture's text, an
/// attachment or an address. A hit that is no mail of the test mailbox fails the test.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveCompletenessOracleTests
{
    private const int MinTerms = 3;

    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveCompletenessOracleTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void CompletenessOracle_IndexMatchesGroundTruth_ForProbeTerms()
    {
        string hubStore = _fixture.Settings.TestHubStoreDisplayName;
        StoreScopeInfo hubScope = _fixture.GetScope(hubStore);
        string hubStoreId = _fixture.GetComStoreId(hubStore);

        // Every mail of the small test mailbox, read through Outlook.
        IReadOnlyList<ComWalkedItem> walk = _fixture.TestHubWalk;
        List<ComWalkedItem> corpus = walk.Where(i => i.ReceivedTime.HasValue).ToList();
        _output.WriteLine($"walked mail items={walk.Count} with ReceivedTime={corpus.Count}");
        Assert.True(corpus.Count > 0, "test-hub store walk found no mail items with ReceivedTime");

        // How far the index has come, asked before the searches.
        IndexStalenessReport staleness = _fixture.Service.GetStaleness(hubScope.StorePrefix);
        _output.WriteLine($"hub staleness frontierUtc={staleness.NewestIndexedReceivedUtc:O} ageMin={staleness.Age?.TotalMinutes:F1}");

        List<string> terms = SelectProbeTerms(corpus);
        _output.WriteLine("probe terms: " + string.Join(", ", terms));
        Assert.True(terms.Count >= MinTerms, $"only {terms.Count} usable oracle terms derived from the hub corpus");

        foreach (string term in terms)
        {
            VerifyTerm(term, corpus, hubScope, hubStoreId, staleness);
        }
    }

    private void VerifyTerm(
        string term,
        List<ComWalkedItem> corpus,
        StoreScopeInfo hubScope,
        string hubStoreId,
        IndexStalenessReport staleness)
    {
        Regex word = HubCorpus.WordRegex(term);

        var expected = new HashSet<string>(
            corpus.Where(i => word.IsMatch(HubCorpus.TextOf(i))).Select(i => i.EntryId.ToUpperInvariant()),
            StringComparer.OrdinalIgnoreCase);

        List<IndexHit> hits = new List<IndexHit>();
        long queryMs = 0;
        foreach (SearchIn searchIn in new[] { SearchIn.SubjectOnly, SearchIn.BodyOnly })
        {
            IndexSearchResult result = _fixture.Service.Search(new IndexQuery
            {
                Scope = hubScope.StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Words = SearchWords.Parse(term, "query"),
                SearchIn = searchIn,
                Top = 500,
            });
            hits.AddRange(result.Hits.Where(hit => hits.All(known => known.ItemUrl != hit.ItemUrl)));
            queryMs += result.ElapsedMilliseconds;
        }

        // Each hit's mail in Outlook.
        var located = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var locateFailures = new List<IndexHit>();
        foreach (IndexHit hit in hits.Where(h => h.DateReceivedUtc.HasValue))
        {
            HitLocationResult location = HitLocator.Locate(_fixture.Session, hit);
            if (location.EntryId != null)
            {
                located.Add(location.EntryId.ToUpperInvariant());
            }
            else
            {
                locateFailures.Add(hit);
            }
        }

        List<string> expectedOnly = expected.Where(id => !located.Contains(id)).ToList();
        List<string> locatedOnly = located.Where(id => !expected.Contains(id)).ToList();
        _output.WriteLine($"term '{term}': expected={expected.Count} indexHits={hits.Count} located={located.Count} "
            + $"expectedOnly={expectedOnly.Count} locatedOnly={locatedOnly.Count} locateFailures={locateFailures.Count} "
            + $"queryMs={queryMs}");

        // A mail that the index misses has to be newer than what it has come to.
        foreach (string id in expectedOnly)
        {
            ComWalkedItem item = corpus.First(i => string.Equals(i.EntryId, id, StringComparison.OrdinalIgnoreCase));
            bool explained = staleness.NewestIndexedReceivedUtc.HasValue
                && ReceivedBeyondFrontier(item.ReceivedTime!.Value, staleness.NewestIndexedReceivedUtc.Value);
            Assert.True(explained,
                $"term '{term}': item {id} expected from ground truth but missing in the index, "
                + "and not explained by the staleness frontier");
            _output.WriteLine($"  expectedOnly {id} explained by staleness (received beyond frontier)");
        }

        // Hits whose mail does not hold the word in its plain text. Either the index found the word in something else of
        // that mail, which is allowed for a few, or the hit is no mail and none of this test's business. A mail that the
        // walk did not see fails the test.
        int deepContentExtras = 0;
        foreach (string id in locatedOnly)
        {
            ComWalkedItem? walked = corpus.FirstOrDefault(i => string.Equals(i.EntryId, id, StringComparison.OrdinalIgnoreCase));
            if (walked != null)
            {
                Assert.False(word.IsMatch(HubCorpus.TextOf(walked)),
                    $"term '{term}': located item {id} IS a plain-text corpus match but was not in the expected set - oracle bug");
                deepContentExtras++;
                _output.WriteLine($"  locatedOnly {id} is a walked item whose plain subject+body lack the term - "
                    + "index matched deeper content (HTML/attachment/address fields); tolerated + bounded");
                continue;
            }

            ComOpenResult? opened = _fixture.Session.TryOpenItem(id, hubStoreId, out string? error);
            if (opened == null)
            {
                _output.WriteLine($"  locatedOnly {id} no longer opens ({error})");
                Assert.Fail($"term '{term}': located index hit {id} could not be re-opened");
            }

            Assert.True(opened!.ItemClass != 43,
                $"term '{term}': index returned mail item {id} that ground truth does not contain");
            _output.WriteLine($"  locatedOnly {id} is a non-mail item (class={opened.ItemClass}) - outside oracle scope");
        }

        // A hit whose mail cannot be found is an entry that outlived its mail. The product tells an agent to search again
        // then, so a few of them are allowed. Many would mean that the way from a hit to its mail, or the index, is broken.
        foreach (IndexHit residue in locateFailures)
        {
            bool tagged = LiveOutlookTestMailer.MentionsSubjectTag(residue.Subject);
            _output.WriteLine($"  residual row: received={residue.DateReceivedUtc:O} taggedArtifact={tagged} "
                + $"error={HitLocator.Locate(_fixture.Session, residue).Error}");
        }

        // At most one in ten, and always one: on a word with three hits a single such entry is normal.
        int tolerated = locateFailures.Count + deepContentExtras;
        Assert.True(tolerated <= Math.Max(1, hits.Count / 10),
            $"term '{term}': {locateFailures.Count} residual + {deepContentExtras} deep-content rows of {hits.Count} "
            + "index hits - beyond the tolerated minority (locator regression or index integrity problem?)");

        Assert.True(expected.Count > 0, $"term '{term}' unexpectedly has no ground-truth matches");
    }

    /// <summary>
    /// Chooses at least three words. A word is used when it stands by itself wherever it occurs in the mails, without a
    /// letter or a digit beside it, so that the test and the index find it in the same places. The choice is the same each
    /// time: the most frequent word, the one in the middle and the least frequent.
    /// </summary>
    private static List<string> SelectProbeTerms(List<ComWalkedItem> corpus)
    {
        var matchCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var tokenRegex = new Regex("[A-Za-z]{4,}", RegexOptions.CultureInvariant);

        var texts = corpus.Select(HubCorpus.TextOf).ToList();
        var tokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string text in texts)
        {
            foreach (Match m in tokenRegex.Matches(text))
            {
                tokens.Add(m.Value.ToLowerInvariant());
            }
        }

        foreach (string token in tokens)
        {
            if (!HubCorpus.AllOccurrencesAreCleanWords(texts, token))
            {
                continue;
            }

            Regex word = HubCorpus.WordRegex(token);
            int count = texts.Count(t => word.IsMatch(t));
            if (count >= 1)
            {
                matchCounts[token] = count;
            }
        }

        List<string> ordered = matchCounts
            .OrderByDescending(kv => kv.Value)
            .ThenBy(kv => kv.Key, StringComparer.Ordinal)
            .Select(kv => kv.Key)
            .ToList();

        var picked = new List<string>();
        if (ordered.Count > 0)
        {
            picked.Add(ordered[0]);
        }

        if (ordered.Count > 2)
        {
            picked.Add(ordered[ordered.Count / 2]);
        }

        if (ordered.Count > 1)
        {
            picked.Add(ordered[ordered.Count - 1]);
        }

        foreach (string candidate in ordered)
        {
            if (picked.Count >= MinTerms)
            {
                break;
            }

            if (!picked.Contains(candidate, StringComparer.OrdinalIgnoreCase))
            {
                picked.Add(candidate);
            }
        }

        return picked;
    }

    /// <summary>True when the item came in after the newest mail of the index, with a minute of room.</summary>
    private static bool ReceivedBeyondFrontier(DateTime receivedUtc, DateTime frontierUtc) => receivedUtc > frontierUtc.AddSeconds(-60);
}
