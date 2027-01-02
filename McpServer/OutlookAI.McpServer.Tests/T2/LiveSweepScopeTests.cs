// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Two ways in which a search could miss a mail that is there:
/// <list type="number">
/// <item>A mail with one of two words in its subject and the other in its text is found by both words together, and not once
/// <c>search_in</c> asks for the subject or the text alone. Tested on the index itself and through the product.</item>
/// <item>The check of new mail looks where the search looks. A search in one folder checks that folder and those below it, so a
/// mail that a rule put there is found before the index has it. A search of the whole mailbox checks the default folders and no
/// folder that somebody made, so it is refused until the index has that mail, and then finds it.</item>
/// </list>
/// Everything is written in the test mailbox, with the tag and this run's marker, and removed through the tested helpers. The
/// output has counts, times, folder names and the tests' own words.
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

    // ------------------------------------------------ both words together, asked of the index itself

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "GeneratedPopulation")]
    public void IndexTier_TwoTerms_OneInSubjectOneInBody_AreFoundTogether()
    {
        // A mail of the test mailbox with a word in its subject that its text does not have, and one in its text that its subject
        // does not have.
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        StoreScopeInfo hub = LiveIndexScopes.Require(index, Hub);
        (ComWalkedItem Item, string SubjectTerm, string BodyTerm) probe = SelectCrossColumnProbe(index, hub);

        _output.WriteLine(
            $"derived probe: subjectTerm.len={probe.SubjectTerm.Length} bodyTerm.len={probe.BodyTerm.Length} "
            + $"folder={probe.Item.FolderPath}");

        string bothTerms = probe.SubjectTerm + " " + probe.BodyTerm;

        // Both words together find it.
        Assert.True(
            ContainsSubject(Rows(index, hub, bothTerms, SearchIn.Everywhere), probe.Item.Subject),
            "the default scope did not find a mail with one term in the subject and the other in the body "
            + "(cross-column AND regression)");

        // Neither part has both words, so neither alone finds it.
        Assert.False(ContainsSubject(Rows(index, hub, bothTerms, SearchIn.SubjectOnly), probe.Item.Subject));
        Assert.False(ContainsSubject(Rows(index, hub, bothTerms, SearchIn.BodyOnly), probe.Item.Subject));

        // Half of each word is enough.
        string stemmed = Stem(probe.SubjectTerm) + " " + Stem(probe.BodyTerm);
        Assert.True(
            ContainsSubject(Rows(index, hub, stemmed, SearchIn.Everywhere), probe.Item.Subject),
            "half words lost the cross-column match");
    }

    // -------------------------- both questions through the product, with one mail

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void ControlledCorpus_CrossColumnTermsMatch_AndTheSweepFollowsTheSearchScope()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        // One word in the subject and another one in the text. Later the mail is moved to a folder of the test's own, as a rule
        // on the server does with a mail on arrival.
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

            // Both words together find it; the subject alone and the text alone do not.
            string bothTerms = subjectTerm + " " + bodyTerm;
            IReadOnlyList<HitSummary> both = SearchHits(bothTerms, SearchInValues.Default);
            IReadOnlyList<HitSummary> subjectScope = SearchHits(bothTerms, SearchIn.SubjectOnly);
            IReadOnlyList<HitSummary> bodyScope = SearchHits(bothTerms, SearchIn.BodyOnly);

            _output.WriteLine($"tool tier: default={both.Count} subject={subjectScope.Count} body={bodyScope.Count}");
            Assert.Contains(both, h => h.Subject == seedSubject);
            Assert.DoesNotContain(subjectScope, h => h.Subject == seedSubject);
            Assert.DoesNotContain(bodyScope, h => h.Subject == seedSubject);

            // Each word is found in its own part.
            Assert.Contains(SearchHits(subjectTerm, SearchIn.SubjectOnly), h => h.Subject == seedSubject);
            Assert.Contains(SearchHits(bodyTerm, SearchIn.BodyOnly), h => h.Subject == seedSubject);

            // The mail goes to a folder that the check of a whole mailbox does not look in.
            string probeTerm = subjectTerm;
            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, _fixture.TestFolderName));
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;
            _output.WriteLine($"seed filed into non-default folder '{_fixture.TestFolderName}'");

            // A search in that folder checks that folder.
            SearchOutcome folderScoped = Service.SearchWhenReady(new SearchRequest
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

            // The check saw the mail, however fast Windows Search took it in.
            Assert.True(
                folderScoped.Sweep.ItemsSeen >= 1,
                $"the folder-scoped sweep must have seen the rule-filed mail; itemsSeen={folderScoped.Sweep.ItemsSeen}");

            HitSummary hit = Assert.Single(folderScoped.Hits, h => h.Subject == seedSubject);

            // Not asserted: that the hit came from the check. When Windows Search has the mail already, the index's copy is the hit
            // and the check's copy is counted as a duplicate. A check that missed the folder gives neither of the two.
            Assert.True(
                hit.Source == "live" || folderScoped.Sweep.Duplicates >= 1,
                $"the sweep must have found the rule-filed mail, live or as a merge duplicate; "
                + $"source={hit.Source} duplicates={folderScoped.Sweep.Duplicates} itemsSeen={folderScoped.Sweep.ItemsSeen}");
            _output.WriteLine(
                $"THE regression: rule-filed mail found by the folder-scoped freshness sweep "
                + $"(source={hit.Source}, duplicates={folderScoped.Sweep.Duplicates})");

            // A search of the whole mailbox checks the folders where mail arrives and not this one. So it is refused until the
            // index has the mail, and then finds it there. It comes right after the search in the folder: if it were given what
            // that one kept, one folder would pass for the whole mailbox.
            SearchOutcome storeWide = Service.SearchWhenReady(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });
            Assert.True(storeWide.Sweep!.Performed, "the store-wide sweep must run");
            Assert.Equal(MailService.DefaultSweepScopeDescription, storeWide.Sweep.Scope);
            Assert.True(storeWide.Sweep.FoldersSwept >= 3,
                $"a narrow folder sweep leaked into a store-wide search (foldersSwept={storeWide.Sweep.FoldersSwept})");
            Assert.DoesNotContain(storeWide.Sweep.Folders ?? Array.Empty<string>(),
                f => f.EndsWith("/" + _fixture.TestFolderName, StringComparison.OrdinalIgnoreCase));
            Assert.Contains(storeWide.Hits, h => h.Subject == seedSubject && h.Folder == _fixture.TestFolderName && h.Source == "index");
            _output.WriteLine(
                $"store-wide: scope='{storeWide.Sweep.Scope}' folders={storeWide.Sweep.FoldersSwept} "
                + $"({storeWide.Sweep.ElapsedMs} ms) - custom folder not swept, its mail found in the index");

            // And back: a search in the folder is not given what the search of the whole mailbox kept.
            SearchOutcome repeat = Service.SearchWhenReady(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = LiveIds.FolderId(Service, Hub, _fixture.TestFolderName),
                Top = MailService.SearchTopCap,
                SnippetChars = 0,
            });
            Assert.Equal("folder", repeat.Sweep!.Scope);
            Assert.Contains(repeat.Hits, h => h.Subject == seedSubject);
            _output.WriteLine($"repeat folder-scoped search: {repeat.Sweep.ElapsedMs} ms");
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
        // Only folders outside Deleted Items count. An empty test folder can stay in Deleted Items until Outlook restarts
        // (LiveOutlookTestMailer.DeleteTestFolders), and then it is reported.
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
        // A folder id is looked up before anything is searched: in the index for a local mail file, through Outlook otherwise.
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
        // What every search checks that names no folder: the folders of each mailbox where mail arrives, and the Outbox and Drafts.
        ComSweepResult hubSweep = _fixture.VerifySession.SweepFoldersNewerThan(
            DateTime.UtcNow.AddMinutes(-15), perFolderCap: 50, includeBodies: false, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));

        // Each of them is read, or is there and cannot be read, or is not there at all. The last is no gap. If it were counted as
        // one, every search of a mailbox without, say, a Junk Email folder would call itself incomplete.
        Assert.Equal(
            OutlookComSession.DefaultSweepFolderKinds.Count,
            hubSweep.FoldersSwept + hubSweep.FoldersSkipped + hubSweep.FoldersAbsent);
        Assert.Equal(hubSweep.FoldersSwept, hubSweep.SweptFolders.Count);
        Assert.All(hubSweep.SweptFolders, f => Assert.StartsWith(Hub + "/", f, StringComparison.OrdinalIgnoreCase));
        _output.WriteLine(
            $"hub default sweep folders: [{string.Join(", ", hubSweep.SweptFolders)}] "
            + $"skipped={hubSweep.FoldersSkipped} absent={hubSweep.FoldersAbsent}");

        // Every search that names no mailbox runs this, so it has to stay quick.
        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        ComSweepResult allStores = _fixture.VerifySession.SweepFoldersNewerThan(
            DateTime.UtcNow.AddMinutes(-15), perFolderCap: 50, includeBodies: false, onlyStore: null);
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
    public void DefaultSweep_InHalfItsTime_StopsAndCoversFewerFolders()
    {
        DateTime since = DateTime.UtcNow.AddMinutes(-15);

        // Once without a clock: the first look at a folder is the slowest, and the limit below is half of what a later one takes.
        _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null);

        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
        ComSweepResult whole = _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null);
        int half = (int)Math.Max(1, clock.ElapsedMilliseconds / 2);

        ComSweepResult stopped = _fixture.VerifySession.SweepFoldersNewerThan(since, 50, false, null, timeBudgetMs: half);

        _output.WriteLine($"a whole sweep: {whole.FoldersSwept} folders in {half * 2} ms; given {half} ms: {stopped.FoldersSwept} folders");
        Assert.True(stopped.FoldersSwept < whole.FoldersSwept, "the sweep reached its limit and still covered every folder");

        // Folders that it did not reach are in none of its numbers. A search finds them missing by itself: it compares the folders
        // that were read with the index's numbers.
        Assert.True(Accounted(stopped) < Accounted(whole), "the sweep accounts for folders it did not reach");

        // It keeps what it has: the folders it did reach are the first ones of the whole check.
        Assert.Equal(whole.SweptFolders.Take(stopped.FoldersSwept), stopped.SweptFolders);

        static int Accounted(ComSweepResult sweep) => sweep.FoldersSwept + sweep.FoldersSkipped + sweep.FoldersAbsent;
    }

    // ------------------------------------------------------------------ helpers

    private IReadOnlyList<HitSummary> SearchHits(string query, SearchIn searchIn)
    {
        return Service.SearchWhenReady(new SearchRequest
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

    private static string Stem(string term)
    {
        return term.Length >= 5 ? term.Substring(0, term.Length - 2) : term;
    }

    private static bool ContainsSubject(IReadOnlyList<IndexHit> hits, string? subject)
    {
        return hits.Any(h => string.Equals(h.Subject, subject, StringComparison.Ordinal));
    }

    private static IReadOnlyList<IndexHit> Rows(
        IndexSearchService index, StoreScopeInfo scope, string words, SearchIn searchIn)
    {
        return index.Search(new IndexQuery
        {
            Scope = scope.StorePrefix,
            Words = SearchWords.Parse(words, "query"),
            SearchIn = searchIn,
            Kinds = KindFilter.MailKindOnly,
            Top = 5000,
        }).Hits;
    }

    /// <summary>
    /// A mail of the test mailbox with a word that only its subject has and a word that only its text has. Outlook's folders give
    /// the candidates and the index confirms them, because the index can still hold a mail that was deleted, and finds words by
    /// other rules than a search for a piece of text.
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
                continue; // the checks know the mail by its subject, so no other mail may have it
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
        return ContainsSubject(Rows(index, hub, subjectTerm, SearchIn.SubjectOnly), subject)
            && !ContainsSubject(Rows(index, hub, subjectTerm, SearchIn.BodyOnly), subject)
            && ContainsSubject(Rows(index, hub, bodyTerm, SearchIn.BodyOnly), subject)
            && !ContainsSubject(Rows(index, hub, bodyTerm, SearchIn.SubjectOnly), subject);
    }
}
