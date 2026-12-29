using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2 live acceptance for soak fix 13 - the two recall fixes:
/// <list type="number">
/// <item><b>Cross-column AND.</b> A mail whose first query term appears only in the
/// SUBJECT and whose second appears only in the BODY must be found by
/// <c>query="A B"</c>, and must NOT be found once <c>search_in</c> narrows to one of
/// them. Proven on the index tier from the hub's own ground truth (read-only, terms
/// derived per item so a shifting corpus moves the expectation) and end-to-end on the
/// tool tier with a controlled corpus.</item>
/// <item><b>Sweep folder coverage.</b> The freshness sweep follows the SEARCH scope: a
/// folder-scoped search sweeps that folder (and its subfolders), so mail placed in a
/// NON-default folder - the rule-filed-on-arrival case - is found before the index has
/// it. The store-wide default set deliberately does NOT cover custom folders; that
/// residual gap is asserted here so it stays documented rather than assumed.</item>
/// </list>
/// All writes target the hub (S2), carry the run tag + marker (S3), are removed via the
/// TESTED allowlist helpers only, and the fixture's whole-store reconciliation runs
/// afterwards. Business stores are not touched. Logging is counts, timings and
/// self-authored markers only (S4).
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveSweepScopeTests
{
    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSweepScopeTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    // ------------------------------------------------ fix 1: cross-column AND (index tier)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "GeneratedPopulation")]
    public void IndexTier_TwoTerms_OneInSubjectOneInBody_AreFoundTogether()
    {
        // Ground truth: a hub mail carrying a word in its subject that its own body does
        // not contain, plus a word in its body that its own subject does not contain.
        // Before this fix the index tier ANDed the terms inside each column, so such a
        // mail matched NOTHING - the terms never co-occur in one column.
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        StoreScopeInfo hub = LiveIndexScopes.Require(index, Hub);
        (ComWalkedItem Item, string SubjectTerm, string BodyTerm) probe = SelectCrossColumnProbe(index, hub);

        _output.WriteLine(
            $"derived probe: subjectTerm.len={probe.SubjectTerm.Length} bodyTerm.len={probe.BodyTerm.Length} "
            + $"folder={probe.Item.FolderPath}");

        string[] bothTerms = { probe.SubjectTerm, probe.BodyTerm };

        // THE regression: both terms together, default scope.
        Assert.True(
            ContainsSubject(Rows(index, hub, bothTerms, SearchIn.SubjectAndBody), probe.Item.Subject),
            "the default scope did not find a mail with one term in the subject and the other in the body "
            + "(cross-column AND regression)");

        // Narrowing to one part must NOT find it - neither part holds both terms.
        Assert.False(ContainsSubject(Rows(index, hub, bothTerms, SearchIn.SubjectOnly), probe.Item.Subject));
        Assert.False(ContainsSubject(Rows(index, hub, bothTerms, SearchIn.BodyOnly), probe.Item.Subject));

        // Prefix stems keep working in both positions of a multi-term query.
        string[] stemmed = { Stem(probe.SubjectTerm), Stem(probe.BodyTerm) };
        Assert.True(
            ContainsSubject(Rows(index, hub, stemmed, SearchIn.SubjectAndBody), probe.Item.Subject),
            "prefix stems lost the cross-column match");
    }

    // -------------------------- fix 1 (tool tier) + fix 2, on ONE controlled corpus

    [Fact]
    [Trait("Requires", "Transport")]
    public void ControlledCorpus_CrossColumnTermsMatch_AndTheSweepFollowsTheSearchScope()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        // One seed carries both regressions: its subject and body hold DISJOINT probe
        // terms (fix 1), and it then gets filed into a non-default folder the way a
        // server-side rule would (fix 2 - the live case is a shared mailbox's monitoring alerts
        // landing in Deleted Items on arrival). One delivery, both contracts.
        string subjectTerm = "sfxsubj" + Marker;
        string bodyTerm = "sfxbody" + Marker;
        string seedSubject = _fixture.TaggedSubject("crosscolumn " + subjectTerm);
        string seedBody = "Cross-column and rule-filed probe " + bodyTerm + " (soak fix 13).";
        string? entryId = null;
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, seedBody, null);
            entryId = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc).EntryId;
            _output.WriteLine("seed arrived in hub Inbox (subject term and body term are disjoint)");

            // --- fix 1, end to end: both terms together match, either part alone does not.
            string bothTerms = subjectTerm + " " + bodyTerm;
            IReadOnlyList<HitSummary> both = SearchHits(bothTerms, SearchInValues.Default);
            IReadOnlyList<HitSummary> subjectScope = SearchHits(bothTerms, SearchIn.SubjectOnly);
            IReadOnlyList<HitSummary> bodyScope = SearchHits(bothTerms, SearchIn.BodyOnly);

            _output.WriteLine($"tool tier: default={both.Count} subject={subjectScope.Count} body={bodyScope.Count}");
            Assert.Contains(both, h => h.Subject == seedSubject);
            Assert.DoesNotContain(subjectScope, h => h.Subject == seedSubject);
            Assert.DoesNotContain(bodyScope, h => h.Subject == seedSubject);

            // Each term alone still resolves in its own part.
            Assert.Contains(SearchHits(subjectTerm, SearchIn.SubjectOnly), h => h.Subject == seedSubject);
            Assert.Contains(SearchHits(bodyTerm, SearchIn.BodyOnly), h => h.Subject == seedSubject);

            // --- fix 2: file the seed into a folder no default sweep covers.
            string probeTerm = subjectTerm;
            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, _fixture.TestFolderName));
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;
            _output.WriteLine($"seed filed into non-default folder '{_fixture.TestFolderName}'");

            // A store-scoped search sweeps the arrival-path default set - NOT custom
            // folders. That residual gap is pinned here so it cannot change silently.
            Service.ClearSweepCache();
            SearchOutcome storeWide = Service.Search(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });
            Assert.NotNull(storeWide.Sweep);
            Assert.True(storeWide.Sweep!.Performed, "the store-wide sweep must run");
            Assert.Equal(MailService.DefaultSweepScopeDescription, storeWide.Sweep.Scope);
            Assert.True(storeWide.Sweep.FoldersSwept >= 3,
                $"the default set should cover the arrival-path folders, swept {storeWide.Sweep.FoldersSwept}");
            Assert.DoesNotContain(storeWide.Sweep.Folders ?? Array.Empty<string>(),
                f => f.EndsWith("/" + _fixture.TestFolderName, StringComparison.OrdinalIgnoreCase));
            _output.WriteLine(
                $"store-wide sweep: scope='{storeWide.Sweep.Scope}' folders={storeWide.Sweep.FoldersSwept} "
                + $"({storeWide.Sweep.ElapsedMs} ms) - custom folder not covered, as designed");

            // --- folder-scoped search: the sweep follows the scope and finds it live.
            Service.ClearSweepCache();
            SearchOutcome folderScoped = Service.Search(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = LiveIds.FolderId(Service, Hub, _fixture.TestFolderName),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });

            Assert.NotNull(folderScoped.Sweep);
            Assert.True(folderScoped.Sweep!.Performed, "the folder-scoped sweep must run");
            Assert.Equal("folder", folderScoped.Sweep.Scope);
            Assert.True(folderScoped.Sweep.FoldersSwept >= 1);
            Assert.NotNull(folderScoped.Sweep.Folders);
            Assert.Contains(folderScoped.Sweep.Folders!,
                f => f.Equals(Hub + "/" + _fixture.TestFolderName, StringComparison.OrdinalIgnoreCase));
            _output.WriteLine(
                $"folder-scoped sweep: scope='{folderScoped.Sweep.Scope}' folders={folderScoped.Sweep.FoldersSwept} "
                + $"({folderScoped.Sweep.ElapsedMs} ms) folders=[{string.Join(", ", folderScoped.Sweep.Folders!)}]");

            // The sweep must have SEEN the rule-filed mail. This is the regression guard,
            // and it holds regardless of how quickly Windows Search catches up.
            Assert.True(
                folderScoped.Sweep.ItemsSeen >= 1,
                $"the folder-scoped sweep must have seen the rule-filed mail; itemsSeen={folderScoped.Sweep.ItemsSeen}");

            HitSummary hit = Assert.Single(folderScoped.Hits, h => h.Subject == seedSubject);

            // Deliberately NOT Assert.Equal("live", hit.Source).
            //
            // That asserted the seed was still UNINDEXED at this moment, which is a race
            // against the Windows Search indexer, not a property of the sweep. It failed
            // on 2026-08-16 during a 15-minute full live run - the indexer simply got
            // there first - while this test's own output showed the sweep working
            // perfectly. A test that goes red when the product is right trains people to
            // ignore red.
            //
            // The merge is what makes the weaker-looking form still strict: when the seed
            // is in BOTH tiers the index copy wins the hit and the sweep's copy is counted
            // as a duplicate. So "live, or index with a duplicate" covers exactly the two
            // legitimate outcomes, and a sweep that missed the folder produces neither -
            // it yields an index-only hit with no duplicate, which fails here.
            Assert.True(
                hit.Source == "live" || folderScoped.Sweep.Duplicates >= 1,
                $"the sweep must have found the rule-filed mail, live or as a merge duplicate; "
                + $"source={hit.Source} duplicates={folderScoped.Sweep.Duplicates} itemsSeen={folderScoped.Sweep.ItemsSeen}");
            _output.WriteLine(
                $"THE regression: rule-filed mail found by the folder-scoped freshness sweep "
                + $"(source={hit.Source}, duplicates={folderScoped.Sweep.Duplicates})");

            // --- cache-key correctness, live: the folder-scoped sweep just populated the
            // cache; a store-wide search within the TTL must NOT be served that narrow
            // result (it would report one folder of coverage as the whole gap).
            SearchOutcome afterScoped = Service.Search(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });
            Assert.Equal(MailService.DefaultSweepScopeDescription, afterScoped.Sweep!.Scope);
            Assert.True(afterScoped.Sweep.FoldersSwept >= 3,
                $"a narrow folder sweep leaked into a store-wide search (foldersSwept={afterScoped.Sweep.FoldersSwept})");
            Assert.DoesNotContain(afterScoped.Sweep.Folders ?? Array.Empty<string>(),
                f => f.EndsWith("/" + _fixture.TestFolderName, StringComparison.OrdinalIgnoreCase));
            _output.WriteLine("cache key separates the folder scope from the store-wide scope");

            // --- and the folder scope is itself cacheable (rapid iteration stays cheap).
            SearchOutcome repeat = Service.Search(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = LiveIds.FolderId(Service, Hub, _fixture.TestFolderName),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });
            Assert.Equal("folder", repeat.Sweep!.Scope);
            Assert.Contains(repeat.Hits, h => h.Subject == seedSubject);
            _output.WriteLine($"repeat folder-scoped search: cached={repeat.Sweep.Cached} ({repeat.Sweep.ElapsedMs} ms)");
        }
        finally
        {
            CleanUp(entryId);
        }

        int remaining = LiveOutlookTestMailer.CountTaggedArtifactsAfterPurgingStragglers(
            Hub, Marker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive, out int stragglers);
        if (stragglers > 0)
        {
            _output.WriteLine($"post-test: {stragglers} late-materialized self-send copy/copies purged (documented lag)");
        }

        Assert.Equal(0, remaining);
        // Folders: LIVE ones only - an empty test folder can wedge in Deleted Items
        // for the rest of an Outlook session (documented in DeleteTestFolders, which
        // tolerates and reports it). Asserting the raw count pins that limitation
        // instead of the contract; see TestFolderReading.
        TestFolderReading testFolders = LiveOutlookTestMailer.ReadTestFolders(Hub);
        Assert.Equal(0, testFolders.Standing);
        if (testFolders.EmptyInDeletedItems > 0)
        {
            Console.WriteLine($"cleanup[{Hub}]: {testFolders.EmptyInDeletedItems} empty test folder(s) wedged in Deleted Items "
                + "until Outlook restarts (documented same-session limitation, no items involved)");
        }
        _output.WriteLine(_fixture.VerifyHubReconciled());
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void FolderScopedSweep_AnUnknownFolderId_IsRefusedBeforeAnythingIsSwept()
    {
        // Before Q131-Q136 a folder PATH that matched nothing reached the sweep, which skipped it with
        // advice. A folder ID is looked up first - through the index for a local mail file, through
        // Outlook otherwise - and one no folder has is refused with nothing searched.
        Service.ClearSweepCache();
        ArgumentException refused = Assert.Throws<ArgumentException>(() => Service.Search(new SearchRequest
        {
            Query = "sfxnothing" + Marker,
            FolderId = LiveIds.UnknownFolderIdIn(Service, Hub),
            Top = 10,
            SnippetChars = 0,
        }));

        Assert.Contains("No folder in this Outlook profile has the ID", refused.Message, StringComparison.Ordinal);
        _output.WriteLine("unknown folder ID refused: " + refused.Message);
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void DefaultSweep_CoversTheArrivalPathFolders_WithinBudget()
    {
        // The default set is the freshness contract for every non-folder-scoped search:
        // Inbox, Sent Items, Deleted Items and Junk Email of each store in scope.
        ComSweepResult hubSweep = _fixture.VerifySession.SweepFoldersNewerThan(
            DateTime.UtcNow.AddMinutes(-15), perFolderCap: 50, includeBodies: false, onlyStoreDisplayName: Hub);

        // Every folder in the set is accounted for, in one of three ways: swept, skipped
        // (there and unreadable - a coverage hole) or absent (the store has no such default
        // folder - nothing to cover, and NOT a hole). Absence used to be counted as a skip,
        // which made every non-folder-scoped search on such a profile report itself
        // degraded; the sum is what proves the split loses nothing.
        Assert.Equal(
            OutlookComSession.DefaultSweepFolderKinds.Count,
            hubSweep.FoldersSwept + hubSweep.FoldersSkipped + hubSweep.FoldersAbsent);
        Assert.Equal(hubSweep.FoldersSwept, hubSweep.SweptFolders.Count);
        Assert.All(hubSweep.SweptFolders, f => Assert.StartsWith(Hub + "/", f, StringComparison.OrdinalIgnoreCase));
        _output.WriteLine(
            $"hub default sweep folders: [{string.Join(", ", hubSweep.SweptFolders)}] "
            + $"skipped={hubSweep.FoldersSkipped} absent={hubSweep.FoldersAbsent}");

        // All stores, timed: this runs on EVERY unscoped search, so it has to stay cheap.
        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        ComSweepResult allStores = _fixture.VerifySession.SweepFoldersNewerThan(
            DateTime.UtcNow.AddMinutes(-15), perFolderCap: 50, includeBodies: false, onlyStoreDisplayName: null);
        clock.Stop();

        Assert.True(allStores.FoldersSwept >= hubSweep.FoldersSwept);
        _output.WriteLine(
            $"all-stores default sweep: {allStores.FoldersSwept} folders swept, {allStores.FoldersSkipped} skipped, "
            + $"{allStores.FoldersAbsent} absent (stores without that default folder), {clock.ElapsedMilliseconds} ms");
        Assert.True(clock.ElapsedMilliseconds < 5000,
            $"the always-on default sweep took {clock.ElapsedMilliseconds} ms - far outside its measured budget");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void DefaultSweep_InHalfItsTime_SaysItStoppedAndCoversFewerFolders()
    {
        DateTime since = DateTime.UtcNow.AddMinutes(-15);

        // Once untimed: the first look at a folder is the slowest, and the limit below is half of what a later one takes.
        _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null);

        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        ComSweepResult whole = _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null);
        int half = (int)Math.Max(1, clock.ElapsedMilliseconds / 2);

        ComSweepResult stopped = _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null, timeBudgetMs: half);

        _output.WriteLine($"a whole sweep: {whole.FoldersSwept} folders in {half * 2} ms; given {half} ms: {stopped.FoldersSwept} folders");
        Assert.False(whole.SweepBudgetExpired);
        Assert.True(stopped.SweepBudgetExpired, "the sweep did not say that it reached its limit");
        Assert.True(stopped.FoldersSwept < whole.FoldersSwept, "the sweep reached its limit and still covered every folder");

        // It keeps what it has: the folders it did reach are the first ones of the whole sweep.
        Assert.Equal(whole.SweptFolders.Take(stopped.FoldersSwept), stopped.SweptFolders);
    }

    // ------------------------------------------------------------------ helpers

    private IReadOnlyList<HitSummary> SearchHits(string query, SearchIn searchIn)
    {
        Service.ClearSweepCache();
        return Service.Search(new SearchRequest
        {
            Query = query,
            SearchIn = searchIn,
            StoreId = LiveIds.StoreId(Service, Hub),
            IncludeAttachmentHits = false,
            Top = MailService.SearchTopCap,
            SnippetChars = 0,
        }).Hits;
    }

    private void CleanUp(string? entryId) => _fixture.CleanUpHub(new[] { entryId });

    // The seed's arrival wait is LiveInboxArrival.WaitFor (2026-10-03). This file kept a SEVENTH
    // copy of that loop, which walked the hub every three seconds and never asked Outlook to
    // deliver - so on the first guest live run, where one SendAndReceive had fetched from the
    // local sink before the submission landed, the seed sat in the sink for the whole 240 s and
    // the test failed for the mail server's sake. The shared wait nudges delivery as it polls.

    private static string Stem(string term)
    {
        return term.Length >= 5 ? term.Substring(0, term.Length - 2) + "*" : term;
    }

    private static bool ContainsSubject(IReadOnlyList<IndexHit> hits, string? subject)
    {
        return hits.Any(h => string.Equals(h.Subject, subject, StringComparison.Ordinal));
    }

    private static IReadOnlyList<IndexHit> Rows(
        IndexSearchService index, StoreScopeInfo scope, IReadOnlyList<string> terms, SearchIn searchIn)
    {
        return index.Search(new IndexQuery
        {
            Scope = scope.StorePrefix,
            Terms = terms,
            SearchIn = searchIn,
            Kinds = KindFilter.MailKindOnly,
            Top = 5000,
        }).Hits;
    }

    /// <summary>
    /// Picks a hub mail plus a (subjectTerm, bodyTerm) pair that the INDEX confirms is
    /// split across the two columns for that item: the subject term is found by a
    /// subject-scoped query and not by a body-scoped one, and vice versa. Ground truth
    /// (the COM walk) proposes candidates; the catalog confirms them, because index rows
    /// outlive deleted items (Phase-2 fact 9) and tokenization is not the substring rule.
    /// </summary>
    private (ComWalkedItem Item, string SubjectTerm, string BodyTerm) SelectCrossColumnProbe(
        IndexSearchService index, StoreScopeInfo hub)
    {
        IReadOnlyList<ComWalkedItem> corpus = _fixture.VerifySession.WalkStoreMailItems(Hub);
        Assert.True(corpus.Count > 0, "hub corpus is empty");

        var tokens = new Regex("[A-Za-z]{5,20}", RegexOptions.CultureInvariant);
        var subjectCounts = corpus
            .Where(i => i.Subject != null)
            .GroupBy(i => i.Subject!, StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.Count(), StringComparer.Ordinal);

        foreach (ComWalkedItem item in corpus)
        {
            string subject = item.Subject ?? string.Empty;
            string body = item.Body ?? string.Empty;
            if (subject.Length == 0 || body.Length == 0 || subjectCounts[subject] != 1)
            {
                continue; // identity below is by subject - it has to be unique
            }

            foreach (string subjectTerm in Distinct(tokens, subject, body))
            {
                foreach (string bodyTerm in Distinct(tokens, body, subject))
                {
                    if (!IsSplitConfirmedByIndex(index, hub, item.Subject, subjectTerm, bodyTerm))
                    {
                        continue;
                    }

                    return (item, subjectTerm, bodyTerm);
                }
            }
        }

        Assert.Fail("no hub mail offers an index-confirmed subject-term/body-term split - the corpus moved");
        return default;
    }

    private static IEnumerable<string> Distinct(Regex tokens, string ownField, string otherField)
    {
        return tokens.Matches(ownField)
            .Select(m => m.Value.ToLowerInvariant())
            .Distinct(StringComparer.Ordinal)
            .Where(t => otherField.IndexOf(t, StringComparison.OrdinalIgnoreCase) < 0)
            .Take(6);
    }

    private static bool IsSplitConfirmedByIndex(
        IndexSearchService index, StoreScopeInfo hub, string? subject, string subjectTerm, string bodyTerm)
    {
        return ContainsSubject(Rows(index, hub, new[] { subjectTerm }, SearchIn.SubjectOnly), subject)
            && !ContainsSubject(Rows(index, hub, new[] { subjectTerm }, SearchIn.BodyOnly), subject)
            && ContainsSubject(Rows(index, hub, new[] { bodyTerm }, SearchIn.BodyOnly), subject)
            && !ContainsSubject(Rows(index, hub, new[] { bodyTerm }, SearchIn.SubjectOnly), subject);
    }
}
