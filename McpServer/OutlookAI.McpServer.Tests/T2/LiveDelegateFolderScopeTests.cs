// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The folders of a mailbox that is not one of the user's own accounts. Windows Search holds them flat, as
/// <c>mailbox/folder</c>, while Outlook has them inside one another. A search by the path that Outlook gives would find
/// nothing in a folder inside another, and say nothing about it. These tests hold the product's search against what Outlook
/// has in the folder.
/// <para>
/// They only read these mailboxes, and write down counts and folder paths, never a subject, a sender or a text. The
/// collection is <see cref="LiveCollections.Phase2"/> because its fixture writes nothing.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveDelegateFolderScopeTests
{
    /// <summary>What these tests need, as a refusal names it.</summary>
    private const string DelegatePopulation = "a delegate or shared mailbox to resolve folders in";

    /// <summary>What to do when a line of the output says that a test here proved nothing.</summary>
    private const string DelegateRemedy =
        "To exercise it, run on a profile that opens a delegate or shared mailbox and name that "
        + "mailbox in 'expectedDelegateStoreDisplayNames'. A local PST cannot stand in for one: the "
        + "shape these two tests exist for is Windows Search publishing a delegate mailbox's folders "
        + "FLAT while Outlook nests them, which no PST produces.";

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDelegateFolderScopeTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    /// <summary>
    /// The mailboxes of others that this machine has. Every test here gets them from this method, which says so when there
    /// are none, and refuses on a machine with real mail: a loop over an empty list would pass and prove nothing
    /// (<see cref="LivePopulationCoverage"/>).
    /// </summary>
    private IReadOnlyList<string> DelegateStores(string whatWouldNotRun)
    {
        return LivePopulationCoverage.Require(
            _fixture.Settings,
            _fixture.Settings.ExpectedDelegateStoreDisplayNames,
            DelegatePopulation,
            whatWouldNotRun,
            DelegateRemedy,
            _output.WriteLine);
    }

    /// <summary>
    /// The three ways to a mailbox's folders give the same ones, those inside others included: Outlook's own tree walked folder by
    /// folder, list_folders, and the mailbox's table, by which a search counts. Two folders side by side can have one name, so what is
    /// compared is the paths there are. Where the mailbox gives no table a search asks Outlook folder by folder, and the reason is written down.
    /// </summary>
    [Fact]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOutlookHasOfTheMailbox_IsInTheList_AndInItsTable()
    {
        foreach (string delegateStore in DelegateStores("the comparison of its folders"))
        {
            string[] tree = InOrder(OutlookAsks.FolderCounts(delegateStore).Keys.Select(path => path[1..]));
            string[] listed = InOrder(LiveFolderProbe.FolderTree(Service, delegateStore).Select(f => f.Path));
            MailboxTable table = null!;
            LiveHelperProcess.Run(_output, outlook =>
            {
                ComStoreDetail store = Assert.Single(outlook.Run(s => s.GetStoreDetails()), s => string.Equals(s.DisplayName, delegateStore, StringComparison.OrdinalIgnoreCase));
                table = MailboxTables.Read(
                    outlook.Run(s => s.GetProfileName()), new[] { new ComMailboxToCount(store.StoreId, store.RootFolderEntryId, isShared: true) }, onTheServer: false, MapiQuestions.TimeLimitMs)[0];
            });
            _output.WriteLine($"{tree.Length} folders in Outlook's tree, {tree.Count(p => p.Contains('/'))} of them inside another; {listed.Length} in the list; "
                + (table.NotReadBecause == null
                    ? $"{table.Folders.Count} in the table, {table.Folders.Count(f => f.EntryId == null)} of them without the id Outlook gives"
                    : "no table: " + table.NotReadBecause.Replace(delegateStore, "<mailbox>", StringComparison.OrdinalIgnoreCase)));

            Assert.Equal(tree, listed);
            if (table.NotReadBecause == null)
            {
                // Outlook does not list every folder below "Sync Issues", so some are in the table alone; a search leaves
                // them all out.
                ComFolderCounts counted = OutlookComSession.CountsOf(table, MailService.FolderWalkAbsoluteCap)!;
                string[] inTheTable = InOrder(counted.Folders.Select(f => f.Path));
                Assert.Empty(tree.Except(inTheTable, StringComparer.OrdinalIgnoreCase));
                Assert.Empty(InOrder(counted.Folders.Where(f => !f.IsSyncIssues).Select(f => f.Path)).Except(tree, StringComparer.OrdinalIgnoreCase));
            }
        }

        static string[] InOrder(IEnumerable<string> paths) => paths.Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.Ordinal).ToArray();
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void DelegateSubfolders_AreReachableAgain_AndTheOldNestedShapeStillReturnsZero()
    {
        // On a test machine without such a mailbox the method above only writes that down, so the test itself fails when it
        // was selected there.
        IReadOnlyList<string> delegates = DelegateStores("the delegate nested-subfolder probe");
        Assert.True(delegates.Count > 0, "the live settings must name at least one delegate store");

        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        int provenSubfolders = 0;

        foreach (string delegateStore in delegates)
        {
            if (!LiveSharedMailboxArrival.IsHere(_output, delegateStore))
            {
                _ = LivePopulationCoverage.Require(
                    _fixture.Settings, Array.Empty<string>(), LiveStaleIndexRowTests.NestedPathPopulation, "the search of a folder inside another", DelegateRemedy, _output.WriteLine);
                provenSubfolders++;
                continue;
            }

            // A folder inside another that holds mail, by what Outlook says. It is found while the test runs, because no
            // name of a real mailbox may stand in this repository.
            string delegateRoot = LiveFolderProbe.ResolveDelegateRootScope(index, delegateStore);
            Assert.True(
                MapiItemUrl.TryBuildFolderPathDisplay(delegateRoot, out string? rootPath) && rootPath != null,
                "the delegate root scope must yield a folder display path");

            // The number of items is not enough: the largest folder can be a calendar, which has no mail in the index. So a
            // folder counts once the product's search finds mail in it.
            FolderView? nested = null;
            long comCount = 0;
            int newRows = 0;
            foreach (FolderView candidate in LiveFolderProbe.FolderTree(Service, delegateStore)
                .Where(f => f.Path.Contains('/') && (f.Items ?? 0) >= 5)
                .OrderByDescending(f => f.Items ?? 0)
                .Take(12))
            {
                string candidateLeaf = candidate.Path[(candidate.Path.LastIndexOf('/') + 1)..];
                int rows = LiveFolderProbe.DrainCount(index, new IndexQuery
                {
                    Scope = delegateRoot,
                    FolderPathsAnyOf = new[] { rootPath + "/" + candidateLeaf },
                    Kinds = KindFilter.MailKindOnly,
                    Top = 5000,
                });

                if (rows > 0)
                {
                    nested = candidate;
                    comCount = candidate.Items ?? 0;
                    newRows = rows;
                    break;
                }
            }

            Assert.True(nested != null, $"no reachable nested MAIL folder found in delegate store '{delegateStore}'");
            _output.WriteLine($"[{delegateStore}] nested folder '{nested!.Path}' COM items={comCount}");

            // Windows Search has nothing at the path that Outlook gives.
            string oldShape = delegateRoot + "/" + nested.Path;
            int oldRows = LiveFolderProbe.DrainCount(index, new IndexQuery
            {
                Scope = oldShape,
                Kinds = KindFilter.MessagesAndAttachments,
                Top = 5000,
            });
            Assert.Equal(0, oldRows);
            _output.WriteLine($"[{delegateStore}] pre-fix nested URL -> {oldRows} rows (the silent zero)");

            // The mailbox's root and the folder's own name: what the product asks.
            _output.WriteLine($"[{delegateStore}] shipped shape -> {newRows} email rows (COM {comCount})");
            Assert.True(newRows > 0, $"the delegate subfolder is still unreachable ({delegateStore}/{nested.Path})");

            // The index can be a little behind, and a second folder with the same name counts along; a wrong condition would
            // be off by far more.
            double ratio = comCount == 0 ? 1 : newRows / (double)comCount;
            Assert.InRange(ratio, 0.70, 2.00);

            // The whole way, through the product's own search.
            foreach (bool includeSubfolders in new[] { false, true })
            {
                SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
                {
                    StoreId = LiveIds.StoreId(Service, delegateStore),
                    FolderId = LiveIds.FolderId(Service, delegateStore, nested.Path),
                    IncludeSubfolders = includeSubfolders,
                    IndexOnly = true,
                    Top = 5,
                    SnippetChars = 0,
                });

                Assert.NotEmpty(outcome.Hits);
                Assert.All(outcome.Hits, h => Assert.Equal(delegateStore, h.Store));
                Assert.NotNull(outcome.Scope);
                Assert.Equal(nested.Path, outcome.Scope!.Folder);
                Assert.Equal(includeSubfolders, outcome.Scope.IncludeSubfolders);
                Assert.StartsWith("delegate_", outcome.Scope.Shape, StringComparison.Ordinal);

                _output.WriteLine(
                    $"[{delegateStore}] search include_subfolders={includeSubfolders}: hits={outcome.Hits.Count} "
                    + $"shape={outcome.Scope.Shape} "
                    + $"folderNames={outcome.Scope.FolderNamesMatched}");
            }

            provenSubfolders++;
        }

        Assert.Equal(delegates.Count, provenSubfolders);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void DelegateFirstLevelFolders_StillResolve_AndTheWholeMailboxIsUnfiltered()
    {
        foreach (string delegateStore in DelegateStores("the delegate first-level folder probe"))
        {
            _ = LiveSharedMailboxArrival.IsHere(_output, delegateStore);
            IReadOnlyList<FolderView> tree = LiveFolderProbe.FolderTree(Service, delegateStore);
            FolderView? topLevel = tree
                .Where(f => !f.Path.Contains('/') && (f.Items ?? 0) >= 1)
                .OrderByDescending(f => f.Items ?? 0)
                .FirstOrDefault();
            Assert.True(topLevel != null, $"no populated first-level folder in '{delegateStore}'");

            SearchOutcome folderScoped = Service.SearchWhenReady(new SearchRequest
            {
                StoreId = LiveIds.StoreId(Service, delegateStore),
                FolderId = LiveIds.FolderId(Service, delegateStore, topLevel!.Path),
                IncludeSubfolders = false,
                IndexOnly = true,
                Top = 3,
                SnippetChars = 0,
            });
            Assert.NotEmpty(folderScoped.Hits);

            // The whole mailbox needs no condition on folders. The search includes the check of new mail, because a mail
            // that came in just now can be missing from the index, and a search of the index alone refuses for it.
            SearchOutcome wholeStore = LiveSharedMailboxArrival.Search(_output, Service, delegateStore, new SearchRequest
            {
                StoreId = LiveIds.StoreId(Service, delegateStore),
                Top = 3,
                SnippetChars = 0,
            });
            Assert.NotEmpty(wholeStore.Hits);
            Assert.Null(wholeStore.Scope);

            _output.WriteLine(
                $"[{delegateStore}] first-level '{topLevel.Path}' hits={folderScoped.Hits.Count}; "
                + $"whole-mailbox hits={wholeStore.Hits.Count}");
        }
    }
}
