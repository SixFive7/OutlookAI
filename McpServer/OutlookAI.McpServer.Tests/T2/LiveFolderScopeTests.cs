// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A search of one folder, in the index and in the sweep that reads Outlook. Without subfolders it narrows; an apostrophe
/// in a folder's name is searched like any other character; an ID no folder has is refused; and a mailbox the index does
/// not hold is refused with the reason, never answered with nothing. <see cref="LiveDelegateFolderScopeTests"/> has the
/// same of a shared mailbox.
/// <para>
/// Safety: every write goes to the hub, carries the run's tag and marker, and is removed through the tested helpers.
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveFolderScopeTests
{
    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFolderScopeTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    // ============================================ 1. narrowing in a primary store (read-only)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "GeneratedPopulation")]
    public void PrimaryStore_ExcludeSubfolders_NarrowsExactly_AndCostsNothing()
    {
        // A primary store's folder with children: with subfolders it must return more rows than without. The store is the
        // first of the indexed stores that is not the hub. Only those have a place in the index; the watched list can
        // name stores that have none.
        string store = _fixture.Settings.RequireIndexedStores()
            .First(s => !string.Equals(s, Hub, StringComparison.OrdinalIgnoreCase));

        IReadOnlyList<FolderView> tree = FolderTree(store);
        IndexSearchService index = IndexSearchService.CreateDefault(out _);

        // The sample alone finds a store only when it is large in the index; LiveIndexScopes finds a small one beside it
        // too.
        StoreScopeInfo scope = LiveIndexScopes.Find(index, store)
            ?? throw new InvalidOperationException($"store scope for '{store}' not discovered");

        // A mail folder whose children hold mail. Item counts alone would also pick Contacts or Calendar, whose items are
        // not mail rows, so a candidate counts only once the search with subfolders returns rows and the one without
        // returns fewer. Smallest first, so that nothing large has to be read.
        FolderView? parent = null;
        FolderScopeResolution? recursive = null;
        FolderScopeResolution? shallow = null;
        IndexQuery recursiveQuery = null!;
        IndexQuery shallowQuery = null!;
        int recursiveRows = 0;
        int shallowRows = 0;

        foreach (FolderView candidate in tree
            .Where(f => (f.Items ?? 0) >= 5 && (f.Items ?? 0) <= 20000
                && tree.Any(c => c.Path.StartsWith(f.Path + "/", StringComparison.OrdinalIgnoreCase)
                    && (c.Items ?? 0) >= 1))
            .OrderBy(f => f.Items ?? 0)
            .Take(12))
        {
            FolderScopeResolution deep = FolderPathScopes.OfPrimary(scope.StorePrefix, candidate.Path, true);
            FolderScopeResolution own = FolderPathScopes.OfPrimary(scope.StorePrefix, candidate.Path, false);

            IndexQuery deepQuery = new() { Scope = deep.Scope, Kinds = KindFilter.MessagesAndAttachments, Top = 5000 };
            IndexQuery ownQuery = new()
            {
                Scope = own.Scope, FolderPathsAnyOf = own.FolderPaths, Kinds = KindFilter.MessagesAndAttachments, Top = 5000,
            };
            int deepRows = DrainCount(index, deepQuery);
            int ownRows = DrainCount(index, ownQuery);
            if (ownRows > 0 && ownRows < deepRows)
            {
                parent = candidate;
                recursive = deep;
                shallow = own;
                recursiveRows = deepRows;
                shallowRows = ownRows;
                recursiveQuery = deepQuery;
                shallowQuery = ownQuery;
                break;
            }
        }

        Assert.True(parent != null, $"no mail folder with populated children found in '{store}'");
        Assert.Null(recursive!.FolderPaths);
        Assert.NotNull(shallow!.FolderPaths);

        // The shortest of three, because a busy machine can hold up any one of them.
        long BestMs(IndexQuery query) => Enumerable.Range(0, 3).Min(_ =>
        {
            System.Diagnostics.Stopwatch one = System.Diagnostics.Stopwatch.StartNew();
            _ = DrainCount(index, query);
            return one.ElapsedMilliseconds;
        });

        long recursiveMs = BestMs(recursiveQuery);
        long shallowMs = BestMs(shallowQuery);
        _output.WriteLine(
            $"[{store}] '{parent!.Path}' recursive={recursiveRows} ({recursiveMs} ms) "
            + $"nonRecursive={shallowRows} ({shallowMs} ms)");

        Assert.True(shallowRows < recursiveRows,
            $"non-recursive scope did not narrow ({shallowRows} vs {recursiveRows})");
        Assert.True(shallowRows > 0, "non-recursive scope returned nothing at all");

        // Attachment rows survive the narrowing, which a DIRECTORY= scope would lose.
        int shallowDocs = DrainCount(index, new IndexQuery
        {
            Scope = shallow.Scope, FolderPathsAnyOf = shallow.FolderPaths, Admits = h => h.IsAttachmentHit, Top = 5000,
        });
        _output.WriteLine($"[{store}] '{parent.Path}' attachment-content rows inside the narrowed scope: {shallowDocs}");

        // The narrowing costs nothing: between -26 and +3 ms in measurements of every shape.
        Assert.True(shallowMs <= recursiveMs + 250,
            $"the non-recursive predicate cost {shallowMs - recursiveMs} ms more than the recursive scope");
    }

    // ================================== 2. include_subfolders end to end (writes in the hub only)

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void HubSubtree_TheSweepHonorsIncludeSubfolders_InEitherOrder()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        // The child carries the test-folder prefix too: the cleanup matches folders by name, so a child without it would
        // survive its parent's removal.
        string parentFolder = _fixture.TestFolderName;
        string childFolder = parentFolder + "/" + _fixture.TestFolderName + "-Nested";
        string probeTerm = "sfxnest" + Marker;
        string seedSubject = _fixture.TaggedSubject("subtree seed " + probeTerm);
        string? entryId = null;
        try
        {
            // A draft needs no mail delivery, and the sweep reads the folder it is in from Outlook, so the index may be
            // behind.
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Folder-scope subtree probe " + probeTerm + ".", display: false);
            entryId = draft.EntryId;
            Assert.False(string.IsNullOrEmpty(entryId));

            string childFolderId = LiveIds.EnsureTestFolder(Service, Hub, childFolder);
            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, childFolderId);
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;
            Assert.Equal(childFolderId, movedItem.ToFolderId);
            _output.WriteLine($"seed filed into '{childFolder}' (made with create_folder, moved by its ID)");

            // The sweep: the flag decides what it walks.
            SearchOutcome shallowSweep = FolderSearch(parentFolder, includeSubfolders: false, probeTerm);
            Assert.Equal("folder (no subfolders)", shallowSweep.Sweep!.Scope);
            Assert.Equal(1, shallowSweep.Sweep.FoldersSwept);
            Assert.DoesNotContain(shallowSweep.Hits, h => h.Subject == seedSubject);

            SearchOutcome recursiveSweep = FolderSearch(parentFolder, includeSubfolders: true, probeTerm);
            Assert.Equal("folder", recursiveSweep.Sweep!.Scope);
            Assert.True(recursiveSweep.Sweep.FoldersSwept >= 2,
                $"the recursive sweep did not walk the subtree (swept {recursiveSweep.Sweep.FoldersSwept})");
            HitSummary live = Assert.Single(recursiveSweep.Hits, h => h.Subject == seedSubject);

            // What is tested is the scope: the search with subfolders returns the seed and the one without does not.
            // Which of the two supplies the row is a race, because Windows Search sometimes has the seed before this line
            // runs, so either source is right.
            Assert.True(
                live.Source is "live" or "index",
                $"unexpected hit source '{live.Source}' for the seeded subfolder item");

            // And the other way round: an answer with subfolders must not reach into the next one without.
            SearchOutcome shallowAgain = FolderSearch(parentFolder, includeSubfolders: false, probeTerm);
            Assert.Equal(1, shallowAgain.Sweep!.FoldersSwept);
            Assert.DoesNotContain(shallowAgain.Hits, h => h.Subject == seedSubject);

            // The child on its own holds the seed: the shallow answers above missed it by scope alone.
            Assert.Contains(FolderSearch(childFolder, includeSubfolders: false, probeTerm).Hits, h => h.Subject == seedSubject);

            _output.WriteLine(
                $"sweep: shallow folders={shallowSweep.Sweep.FoldersSwept} hits={shallowSweep.Hits.Count}; "
                + $"recursive folders={recursiveSweep.Sweep.FoldersSwept} hits={recursiveSweep.Hits.Count} "
                + $"({recursiveSweep.Sweep.ElapsedMs} ms); each gives its own answer, in either order");
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    // ==================================== 3. escaping, and never a silent nothing

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void ApostropheInAFolderName_IsSearchable_InsteadOfThrowing()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        string folder = _fixture.TestFolderName + "-O'Brien";
        string probeTerm = "sfxquote" + Marker;
        string seedSubject = _fixture.TaggedSubject("apostrophe seed " + probeTerm);
        string? entryId = null;
        try
        {
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Apostrophe folder probe " + probeTerm + ".", display: false);
            entryId = draft.EntryId;

            MoveMailOutcome moved = Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, folder));
            MoveItemView movedItem = Assert.Single(moved.Items);
            Assert.True(movedItem.Ok, movedItem.Error);
            entryId = movedItem.NewEntryId!;
            SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
            {
                Query = probeTerm,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = LiveIds.FolderId(Service, Hub, folder),
                Top = 10,
                SnippetChars = 0,
            });

            // The index took the statement, and the item just made is found, by the sweep while the index does not have
            // it yet.
            Assert.NotNull(outcome.Sweep);
            Assert.True(outcome.Sweep!.Performed);
            Assert.Contains(outcome.Hits, h => h.Subject == seedSubject);

            _output.WriteLine($"apostrophe folder searched without throwing: hits={outcome.Hits.Count}, "
                + $"source={outcome.Hits.First(h => h.Subject == seedSubject).Source}");
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    /// <summary>
    /// On both guests a search finds a mail that was filed a moment ago, or it is refused with the reason. A mailbox the
    /// index does not hold is refused for whatever is searched in it, also for a word no mail has: "nothing found" would
    /// claim what nobody looked at. <c>read</c> and Outlook's own conversation work there all the same.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void ASearchFindsWhatWasJustFiled_OrIsRefusedWhereTheIndexDoesNotHoldTheMailbox()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);
        string folder = _fixture.TestFolderName;
        string probeTerm = "sfxnoindex" + Marker;
        string seedSubject = _fixture.TaggedSubject("just filed " + probeTerm);
        string? entryId = null;
        try
        {
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: seedSubject,
                body: "Probe of a mail just filed " + probeTerm + ".", display: false);
            entryId = draft.EntryId;
            MoveItemView moved = Assert.Single(Service.MoveMail(new[] { entryId }, LiveIds.EnsureTestFolder(Service, Hub, folder)).Items);
            Assert.True(moved.Ok, moved.Error);
            entryId = moved.NewEntryId!;

            string storeId = LiveIds.StoreId(Service, Hub);
            SearchRequest inTheFolder = FolderRequest(folder, includeSubfolders: false, probeTerm);
            SearchRequest nothing = new() { Query = "sfxnosuchword" + Marker, StoreId = storeId, Top = 10, SnippetChars = 0 };
            if (LiveSearches.IndexHoldsTheHub(_fixture.Settings))
            {
                Assert.Contains(Service.SearchWhenReady(inTheFolder).Hits, h => h.Subject == seedSubject);
                Assert.Empty(Service.SearchWhenReady(nothing).Hits);
                _output.WriteLine("the hub is indexed: the mail is found where it was filed, and a word no mail has finds nothing");
            }
            else
            {
                SearchRequest indexOnly = FolderRequest(folder, includeSubfolders: false, probeTerm);
                indexOnly.IndexOnly = true;
                foreach (SearchRequest request in new[] { inTheFolder, nothing, indexOnly })
                {
                    _output.WriteLine("refused: " + LiveSearches.AssertRefusedWithoutAnIndex(() => Service.Search(request), Hub).Reason);
                }

                Assert.Throws<SearchRefusedException>(() => Service.Search(new SearchRequest { Query = probeTerm, Top = 10, SnippetChars = 0 }));
                Assert.Equal(seedSubject, Service.Read(entryId, maxBodyChars: 0).Subject);

                ThreadOutcome thread = Service.Thread(null, entryId, storeId);
                Assert.Equal("com", thread.Source);
                Assert.Contains(thread.Hits, h => h.Subject == seedSubject);
            }
        }
        finally
        {
            CleanUp(entryId);
        }

        AssertHubClean();
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult()
    {
        // An ID no folder has is refused, never answered as an empty folder, and a name is not taken for an ID.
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

        // A real folder that holds no match answers, and is empty.
        SearchOutcome realFolder = Service.SearchWhenReady(new SearchRequest
        {
            Query = "sfxabsent" + Marker,
            StoreId = LiveIds.StoreId(Service, Hub),
            FolderId = LiveIds.FolderId(Service, Hub, "Inbox"),
            Top = 5,
            SnippetChars = 0,
            IndexOnly = true,
        });
        Assert.Empty(realFolder.Hits);
        _output.WriteLine("a valid folder without a match is answered, and empty");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    public void TopAboveTheCap_IsReportedAsAClamp()
    {
        SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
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
        return Service.SearchWhenReady(FolderRequest(folder, includeSubfolders, probeTerm));
    }

    private SearchRequest FolderRequest(string folder, bool includeSubfolders, string probeTerm)
    {
        return new SearchRequest
        {
            Query = probeTerm,
            StoreId = LiveIds.StoreId(Service, Hub),
            FolderId = LiveIds.FolderId(Service, Hub, folder),
            IncludeSubfolders = includeSubfolders,
            Top = MailService.SearchTopCap,
            SnippetChars = 0,
        };
    }

    /// <summary>Flattened folder tree of one store (list_folders, all pages).</summary>
    private IReadOnlyList<FolderView> FolderTree(string store) => LiveFolderProbe.FolderTree(Service, store);

    private static int DrainCount(IndexSearchService index, IndexQuery query) => LiveFolderProbe.DrainCount(index, query);

    private void CleanUp(string? entryId) => _fixture.CleanUpHub(new[] { entryId });

    private void AssertHubClean() => _fixture.AssertHubClean(_output.WriteLine);
}
