using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2 live acceptance for soak fix 15 - folder scope across both tiers.
/// <list type="number">
/// <item><b>THE DELEGATE DEFECT (read-only)</b> - moved to
/// <see cref="LiveDelegateFolderScopeTests"/> on 2026-10-03 (Q74 B1): those two tests can only run
/// on the read-only workstation, and this class's collection fixture writes.</item>
/// <item><b>include_subfolders (hub writes).</b> Recursion and narrowing hold in the
/// freshness sweep, and the sweep cache keeps the two apart.</item>
/// <item><b>Escaping + the non-silent zero guard.</b> An apostrophe in a folder name is
/// searchable instead of throwing; a folder path that resolves to nothing says so.</item>
/// </list>
/// SAFETY: every write targets the hub (S2), carries the run tag + marker (S3) and is removed
/// through the TESTED allowlist helpers.
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveFolderScopeTests
{
    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    /// <summary>
    /// How long the index may take to list the item <see cref="AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult"/>
    /// seeds into the hub's Inbox. On the Exchange VM it listed the Inbox copy of a mail the hub sent itself 15.6 s after
    /// the send (LiveFreshModeTests, run 20261216-112655-exchange).
    /// </summary>
    private static readonly TimeSpan IndexListsTheSeedBudget = TimeSpan.FromSeconds(180);

    public LiveFolderScopeTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    // ============================================ 2. primary-store narrowing (read-only)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "GeneratedPopulation")]
    public void PrimaryStore_ExcludeSubfolders_NarrowsExactly_AndCostsNothing()
    {
        // A primary-store folder WITH children: recursive must return strictly more than
        // non-recursive, and the difference must be the children's own populations. The store
        // is the first non-hub entry of the INDEXED list - the list of stores the index tier
        // measures - because this is an index measurement; the watched list can name stores
        // with no index scope at all.
        string store = _fixture.Settings.RequireIndexedStores()
            .First(s => !string.Equals(s, Hub, StringComparison.OrdinalIgnoreCase));

        IReadOnlyList<FolderView> tree = FolderTree(store);
        IndexSearchService index = IndexSearchService.CreateDefault(out _);

        // The unordered 2000-row sample first, then the targeted per-address discovery for a store
        // the sample missed, then the index's store-root listing - the same three steps every live
        // discovery takes (LiveIndexScopes). The sample alone finds a store only when it dominates
        // the index; a small store beside a big one is found by the mail addressed to it.
        StoreScopeInfo scope = LiveIndexScopes.Find(index, store)
            ?? throw new InvalidOperationException($"store scope for '{store}' not discovered");

        // A MAIL folder with populated children. Item counts alone would happily select
        // Contacts or Calendar, whose items are not email rows - so a candidate counts
        // only once its recursive scope actually returns rows AND the narrowed one
        // returns fewer. Smallest first: the assertion needs no big drain.
        FolderView? parent = null;
        FolderScopeResolution? recursive = null;
        FolderScopeResolution? shallow = null;
        int recursiveRows = 0;
        int shallowRows = 0;
        long recursiveMs = 0;
        long shallowMs = 0;

        foreach (FolderView candidate in tree
            .Where(f => (f.Items ?? 0) >= 5 && (f.Items ?? 0) <= 20000
                && tree.Any(c => c.Path.StartsWith(f.Path + "/", StringComparison.OrdinalIgnoreCase)
                    && (c.Items ?? 0) >= 1))
            .OrderBy(f => f.Items ?? 0)
            .Take(12))
        {
            FolderScopeResolution deep = FolderScopeResolver.ForPrimaryStore(scope.StorePrefix, candidate.Path, true);
            FolderScopeResolution own = FolderScopeResolver.ForPrimaryStore(scope.StorePrefix, candidate.Path, false);

            System.Diagnostics.Stopwatch probe = System.Diagnostics.Stopwatch.StartNew();
            int deepRows = DrainCount(index, new IndexQuery
            {
                Scope = deep.Scope, Kinds = KindFilter.MessagesAndAttachments, Top = 5000,
            });
            long deepMs = probe.ElapsedMilliseconds;

            probe.Restart();
            int ownRows = DrainCount(index, new IndexQuery
            {
                Scope = own.Scope, FolderPathsAnyOf = own.FolderPaths, Kinds = KindFilter.MessagesAndAttachments, Top = 5000,
            });
            long ownMs = probe.ElapsedMilliseconds;

            if (ownRows > 0 && ownRows < deepRows)
            {
                parent = candidate;
                recursive = deep;
                shallow = own;
                recursiveRows = deepRows;
                shallowRows = ownRows;
                recursiveMs = deepMs;
                shallowMs = ownMs;
                break;
            }
        }

        Assert.True(parent != null, $"no mail folder with populated children found in '{store}'");
        Assert.Null(recursive!.FolderPaths);
        Assert.NotNull(shallow!.FolderPaths);

        _output.WriteLine(
            $"[{store}] '{parent!.Path}' recursive={recursiveRows} ({recursiveMs} ms) "
            + $"nonRecursive={shallowRows} ({shallowMs} ms)");

        Assert.True(shallowRows < recursiveRows,
            $"non-recursive scope did not narrow ({shallowRows} vs {recursiveRows})");
        Assert.True(shallowRows > 0, "non-recursive scope returned nothing at all");

        // Attachment rows survive the narrowing - the reason DIRECTORY= is not used.
        int shallowDocs = DrainCount(index, new IndexQuery
        {
            Scope = shallow.Scope, FolderPathsAnyOf = shallow.FolderPaths, Kinds = KindFilter.AttachmentsOnly, Top = 5000,
        });
        _output.WriteLine($"[{store}] '{parent.Path}' attachment-content rows inside the narrowed scope: {shallowDocs}");

        // Free, not merely affordable (measured -26 to +3 ms across all shapes).
        Assert.True(shallowMs <= recursiveMs + 250,
            $"the non-recursive predicate cost {shallowMs - recursiveMs} ms more than the recursive scope");
    }

    // ================================== 3. include_subfolders end to end (hub writes only)

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void HubSubtree_TheSweepHonorsIncludeSubfolders_AndTheCacheKeepsThemApart()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        // The CHILD carries the test-folder prefix too: cleanup matches folders by name,
        // so an unprefixed child would survive its parent's removal and strand the tree.
        string parentFolder = _fixture.TestFolderName;
        string childFolder = parentFolder + "/" + _fixture.TestFolderName + "-Nested";
        string probeTerm = "sfxnest" + Marker;
        string seedSubject = _fixture.TaggedSubject("subtree seed " + probeTerm);
        string? entryId = null;
        try
        {
            // A DRAFT seed keeps this test independent of mail delivery AND of index
            // latency: the sweep reads Outlook directly.
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Folder-scope subtree probe " + probeTerm + " (soak fix 15).", display: false);
            entryId = draft.EntryId;
            Assert.False(string.IsNullOrEmpty(entryId));

            string childFolderId = LiveIds.EnsureTestFolder(Service, Hub, childFolder);
            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, childFolderId);
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;
            Assert.Equal(childFolderId, movedItem.ToFolderId);
            _output.WriteLine($"seed filed into '{childFolder}' (made with create_folder, moved by its ID)");

            // --- FRESHNESS SWEEP tier, and the cache key (constraint C6). Order matters:
            // the SHALLOW sweep runs FIRST and populates the cache, so if the flag were
            // missing from the key the recursive search below would be served the shallow
            // entry - and would not find the seed.
            Service.ClearSweepCache();
            SearchOutcome shallowSweep = FolderSearch(parentFolder, includeSubfolders: false, probeTerm);
            Assert.Equal("folder (no subfolders)", shallowSweep.Sweep!.Scope);
            Assert.Equal(1, shallowSweep.Sweep.FoldersSwept);
            Assert.DoesNotContain(shallowSweep.Hits, h => h.Subject == seedSubject);

            SearchOutcome recursiveSweep = FolderSearch(parentFolder, includeSubfolders: true, probeTerm);
            Assert.Equal("folder", recursiveSweep.Sweep!.Scope);
            Assert.True(recursiveSweep.Sweep.FoldersSwept >= 2,
                $"the recursive sweep did not walk the subtree (swept {recursiveSweep.Sweep.FoldersSwept}) - "
                + "a shallow cache entry may have answered a recursive query (C6)");
            Assert.False(recursiveSweep.Sweep.Cached == true,
                "a shallow sweep was served to a recursive query - include_subfolders is missing from the cache key");
            HitSummary live = Assert.Single(recursiveSweep.Hits, h => h.Subject == seedSubject);

            // The contract under test is the SCOPE (C6): the recursive query walks the
            // subtree and returns the seed, the shallow one does not. WHICH tier supplies
            // the row is a race - Windows Search sometimes indexes the seed before this
            // line runs, and then the merged hit is legitimately sourced "index". Pinning
            // "live" pinned the race, and lost it nondeterministically under full-suite
            // load. Either source proves the scope; the shallow asserts above and below
            // are what prove the subfolder flag is honored and cache-keyed.
            Assert.True(
                live.Source is "live" or "index",
                $"unexpected hit source '{live.Source}' for the seeded subfolder item");

            // And the reverse direction: the recursive entry must not answer the shallow
            // query it now precedes in the cache.
            SearchOutcome shallowAgain = FolderSearch(parentFolder, includeSubfolders: false, probeTerm);
            Assert.Equal(1, shallowAgain.Sweep!.FoldersSwept);
            Assert.DoesNotContain(shallowAgain.Hits, h => h.Subject == seedSubject);

            // The child on its own holds the seed: the shallow answers above missed it by scope alone.
            Assert.Contains(FolderSearch(childFolder, includeSubfolders: false, probeTerm).Hits, h => h.Subject == seedSubject);

            _output.WriteLine(
                $"sweep: shallow folders={shallowSweep.Sweep.FoldersSwept} hits={shallowSweep.Hits.Count}; "
                + $"recursive folders={recursiveSweep.Sweep.FoldersSwept} hits={recursiveSweep.Hits.Count} "
                + $"({recursiveSweep.Sweep.ElapsedMs} ms); cache keeps them apart in both directions");
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    // ==================================== 4. escaping + the non-silent zero-row guard

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void ApostropheInAFolderName_IsSearchable_InsteadOfThrowing()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        // ValidateScope used to THROW on any scope containing an apostrophe, so this
        // whole shape was un-searchable by hard exception.
        string folder = _fixture.TestFolderName + "-O'Brien";
        string probeTerm = "sfxquote" + Marker;
        string seedSubject = _fixture.TaggedSubject("apostrophe seed " + probeTerm);
        string? entryId = null;
        try
        {
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Apostrophe folder probe " + probeTerm + " (soak fix 15).", display: false);
            entryId = draft.EntryId;

            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, folder));
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;

            Service.ClearSweepCache();
            SearchOutcome outcome = Service.Search(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = LiveIds.FolderId(Service, Hub, folder),
                Top = 10,
                SnippetChars = 0,
            });

            // The index tier emitted a valid statement (no exception) and the sweep found
            // the item live, which is the freshness contract for a just-created item.
            Assert.NotNull(outcome.Sweep);
            Assert.True(outcome.Sweep!.Performed);
            Assert.Contains(outcome.Hits, h => h.Subject == seedSubject);

            // And the zero-row guard says exactly what the index tier saw. It judges the INDEX
            // tier's own rows, not the merged answer - gap G5, decided in the product and pinned
            // by T1 SearchCoverageClaimTests: a swept item comes from COM and says nothing about
            // whether the index can address the folder. This assertion used to demand the guard
            // stay quiet whenever the merged answer was not empty, the contract G5 replaced; no
            // indexed hub ran it until OutlookAI-Indexed (2026-10-03), where the folder was new to
            // the index and the guard said so. So: its flag and its sentence agree - the sentence found
            // as the product's own words for this scope, never by a phrase of it (ZeroRowGuard,
            // question 11 (b)); an index row for the item means it stays quiet; and a hub that is not
            // indexed has no folder bound to fail at all.
            bool guardSpoke = ZeroRowGuard.Spoke(outcome);
            bool indexServedIt = outcome.Hits.Any(h => h.Subject == seedSubject && h.Source == "index");
            Assert.Equal(outcome.Index?.FolderNotIndexed == true, guardSpoke);
            Assert.False(indexServedIt && guardSpoke, "the index served the item, yet the guard says the folder matched nothing in it");
            if (!_fixture.Settings.IndexedStores.Contains(Hub, StringComparer.OrdinalIgnoreCase))
            {
                Assert.False(guardSpoke, "the hub is not indexed here, so no folder bound can have failed to resolve");
            }

            _output.WriteLine($"apostrophe folder searched without throwing: hits={outcome.Hits.Count}, "
                + $"served by the index={indexServedIt}, zero-row guard={(guardSpoke ? "spoke (the folder is new to the index)" : "quiet")}");
            if (guardSpoke)
            {
                _output.WriteLine("the zero-row guard's sentence: " + ZeroRowGuard.Sentence(outcome));
            }
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    /// <summary>
    /// What a search of the hub says about the index, on a guest that indexes the hub and on one that does not.
    /// An unindexed mailbox cannot be searched in full since the full scan went (question 260): its answer holds
    /// recent mail alone, and must say so before anything else, name the mailbox, and never read as "no such
    /// mail" - also when it is empty. On an indexed hub the same search says none of it.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void ASearchOfAMailboxTheIndexDoesNotHold_SaysSoFirst_AndStillFindsItsRecentMail()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);
        bool indexed = _fixture.Settings.IndexedStores.Contains(Hub, StringComparer.OrdinalIgnoreCase);
        string folder = _fixture.TestFolderName;
        string probeTerm = "sfxnoindex" + Marker;
        string seedSubject = _fixture.TaggedSubject("not indexed seed " + probeTerm);
        string? entryId = null;
        try
        {
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Unindexed mailbox probe " + probeTerm + ".", display: false);
            entryId = draft.EntryId;
            MoveItemView moved = Assert.Single(Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, folder)).Items);
            Assert.True(moved.Ok, moved.Error);
            entryId = moved.NewEntryId!;

            Service.ClearSweepCache();
            SearchOutcome found = FolderSearch(folder, includeSubfolders: false, probeTerm);
            Assert.Contains(found.Hits, h => h.Subject == seedSubject);
            AssertSaysWhetherIndexed(found, indexed, "the search that finds its mail");

            SearchOutcome empty = Service.Search(new SearchRequest
            {
                Query = "sfxnosuchword" + Marker,
                StoreId = LiveIds.StoreId(Service, Hub),
                Top = 10,
                SnippetChars = 0,
            });
            Assert.Empty(empty.Hits);
            AssertSaysWhetherIndexed(empty, indexed, "the search that finds nothing");
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    private void AssertSaysWhetherIndexed(SearchOutcome outcome, bool indexed, string which)
    {
        bool saysFirst = outcome.Advice?.FirstOrDefault()?.StartsWith("NOT IN THE SEARCH INDEX", StringComparison.Ordinal) == true;
        bool flagged = outcome.Index?.StoreNotIndexed == true;
        bool coded = outcome.Sweep?.CoverageGaps?.Contains(FreshMerge.GapNoIndexFrontier) == true;
        _output.WriteLine($"{which}: hub indexed here={indexed}; says it first={saysFirst}, index.storeNotIndexed={flagged}, "
            + $"no_index_frontier={coded}, degraded={outcome.Degraded}, freshness={outcome.Freshness}, hits={outcome.Hits.Count}");

        Assert.Equal(!indexed, flagged);
        Assert.Equal(!indexed, coded);
        Assert.Equal(!indexed, saysFirst);
        if (!indexed)
        {
            Assert.True(outcome.Degraded);
            Assert.Contains(outcome.Sweep!.StoresWithoutIndex!, s => string.Equals(s, Hub, StringComparison.OrdinalIgnoreCase));
            Assert.Contains(MailService.IndexTheStoreRemedy, outcome.Advice![0], StringComparison.Ordinal);
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult()
    {
        // Q131-Q136: a folder is named by its ID, so "a path that resolves to nothing" cannot be asked
        // any more; the nearest question is an ID no folder has, and it must be refused, never answered
        // as an empty folder - nor may a NAME be taken for one.
        Service.ClearSweepCache();
        ArgumentException unknown = Assert.Throws<ArgumentException>(() => Service.Search(new SearchRequest
        {
            Query = "sfxabsent" + Marker,
            FolderId = LiveIds.UnknownFolderIdIn(Service, Hub),
            Top = 5,
            SnippetChars = 0,
            IndexOnly = true,
        }));
        Assert.Contains("No folder in this Outlook profile has the ID", unknown.Message, StringComparison.Ordinal);
        Assert.Contains("find_folder", unknown.Message, StringComparison.Ordinal);

        ArgumentException byName = Assert.Throws<ArgumentException>(() => Service.Search(new SearchRequest
        {
            Query = "sfxabsent" + Marker,
            FolderId = "Inbox",
            Top = 5,
            SnippetChars = 0,
            IndexOnly = true,
        }));
        Assert.Contains("find_folder", byName.Message, StringComparison.Ordinal);
        _output.WriteLine("an unknown folder ID and a folder name are both refused, each with the pointer to find_folder");

        // A REAL folder that simply holds no match must stay quiet - the guard must not
        // cry wolf on every empty result. "Holds no match" is not "holds nothing": a folder with no
        // row in the index at all is what the guard is there to name, whether the index does not
        // cover it yet or it holds no mail (FolderScopeResolver.DescribeUnresolvedFolder names both). The
        // guests' hubs keep mail in their Inbox; the Exchange VM's test account keeps none
        // (Testbed/README.md section 4e), and on an index rebuilt over fresh data files its Inbox has
        // no row (run 20261216-112655-exchange). So when the index lists no row there, the Inbox is
        // given one first - a tagged item of this test's own - and the index has to list it.
        string storeId = LiveIds.StoreId(Service, Hub);
        string inboxId = LiveIds.FolderId(Service, Hub, "Inbox");
        string? entryId = null;
        try
        {
            if (IndexListsMailIn(storeId, inboxId))
            {
                _output.WriteLine("the hub's Inbox: the index lists its mail already, so nothing was seeded");
            }
            else
            {
                string seedTerm = "sfxinboxrow" + Marker;
                string seedSubject = _fixture.TaggedSubject("inbox row " + seedTerm);
                DraftOutcome draft = Service.NewDraft(
                    LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                    body: "Folder-scope probe: one row for the hub's Inbox, " + seedTerm + ".", display: false);
                entryId = draft.EntryId;
                LiveArtifactLedger.Record(Hub, entryId, Marker, nameof(AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult));

                MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, inboxId);
                MoveItemView movedItem = Assert.Single(moved.Items);
                Assert.True(movedItem.Ok, movedItem.Error);
                entryId = movedItem.NewEntryId!;
                LiveArtifactLedger.Record(Hub, entryId, Marker, nameof(AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult));

                // The INDEX must list it - asked index-only, so the freshness sweep cannot be what
                // found it: an item only the sweep returns leaves the folder without a row.
                LiveWaitBudget wait = LiveWaitBudget.Of(IndexListsTheSeedBudget);
                bool listed = false;
                while (!listed && wait.HasTimeLeft)
                {
                    listed = Service.Search(new SearchRequest
                    {
                        Query = seedTerm,
                        StoreId = storeId,
                        FolderId = inboxId,
                        Top = 5,
                        SnippetChars = 0,
                        IndexOnly = true,
                    }).Hits.Any(h => h.Subject == seedSubject && h.Source == "index");
                    if (!listed)
                    {
                        Thread.Sleep(2000);
                    }
                }

                Assert.True(
                    listed,
                    "the index did not list the item seeded into the hub's Inbox within "
                    + IndexListsTheSeedBudget.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
                    + " s, so whether the guard stays quiet on a folder that has rows could not be judged");
                _output.WriteLine("the hub's Inbox: the index listed no row in it, so one tagged item was seeded there; the index listed it after "
                    + wait.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s");
            }

            SearchOutcome realFolder = Service.Search(new SearchRequest
            {
                Query = "sfxabsent" + Marker,
                StoreId = storeId,
                FolderId = inboxId,
                Top = 5,
                SnippetChars = 0,
                IndexOnly = true,
            });
            Assert.Empty(realFolder.Hits);
            Assert.Null(realFolder.Index?.FolderNotIndexed);
            Assert.False(ZeroRowGuard.Spoke(realFolder), "the Inbox has rows in the index, yet the advice holds the zero-row guard's sentence");
            _output.WriteLine("a valid folder that has rows but no match produces no resolution advice");
        }
        finally
        {
            CleanUp(entryId);
        }

        if (entryId != null)
        {
            AssertHubClean();
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void TopAboveTheCap_IsReportedAsAClamp()
    {
        SearchOutcome outcome = Service.Search(new SearchRequest
        {
            StoreId = LiveIds.StoreId(Service, Hub),
            Top = 500,
            SnippetChars = 0,
            IndexOnly = true,
        });

        Assert.NotNull(outcome.Advice);
        Assert.Contains(outcome.Advice!, a => a.Contains("was reduced to 100", StringComparison.Ordinal));
        _output.WriteLine("top clamp reported instead of silently applied");
    }

    // ------------------------------------------------------------------ helpers

    private SearchOutcome FolderSearch(string folder, bool includeSubfolders, string probeTerm)
    {
        return Service.Search(new SearchRequest
        {
            Query = probeTerm,
            StoreId = LiveIds.StoreId(Service, Hub),
            FolderId = LiveIds.FolderId(Service, Hub, folder),
            IncludeSubfolders = includeSubfolders,
            Top = MailService.SearchTopCap,
            SnippetChars = 0,
        });
    }

    /// <summary>
    /// Whether the index lists any mail in <paramref name="folderId"/>: an index-only search with no term, which returns the
    /// folder's own rows and nothing the freshness sweep found.
    /// </summary>
    private bool IndexListsMailIn(string storeId, string folderId)
    {
        Service.ClearSweepCache();
        return Service.Search(new SearchRequest
        {
            StoreId = storeId,
            FolderId = folderId,
            Top = 1,
            SnippetChars = 0,
            IndexOnly = true,
        }).Hits.Any(h => h.Source == "index");
    }

    /// <summary>Flattened folder tree of one store (list_folders, all pages).</summary>
    private IReadOnlyList<FolderView> FolderTree(string store) => LiveFolderProbe.FolderTree(Service, store);

    private static int DrainCount(IndexSearchService index, IndexQuery query) => LiveFolderProbe.DrainCount(index, query);

    private void CleanUp(string? entryId) => _fixture.CleanUpHub(new[] { entryId });

    private void AssertHubClean() => _fixture.AssertHubClean(_output.WriteLine);
}
