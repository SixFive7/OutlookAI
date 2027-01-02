// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The tools that show something in Outlook: goto_folder must bring Outlook's window to the folder asked for,
/// open_in_outlook must open a window for the mail with the EntryID asked for, and show_search_results must drive
/// Outlook's own search.
/// <para>
/// Everything is shown in the test hub. A picture of the screen may show only test data, so the navigation pane and the
/// to-do bar are hidden while one is taken, and it covers Outlook's window alone. The tests close only the windows they
/// opened.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase3)]
[Trait("Category", "Live")]
public sealed class LiveShowMeTests
{
    /// <summary>How long a second COM client may take to see the window the first one just moved.</summary>
    private const int ExplorerSettleSeconds = 10;

    private const int OlNavigationPane = 4;
    private const int OlToDoBar = 5;

    private readonly LivePhase3Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveShowMeTests(LivePhase3Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "InteractiveDesktop")]
    public void GotoFolder_HubFolder_ActiveExplorerCurrentFolderMatches()
    {
        // A folder at the top of the hub, as list_folders names it, so that the test works in every language of Outlook.
        FoldersOutcome folders = Service.ListFolders(LiveIds.StoreId(Service, Hub));
        StoreFoldersView store = Assert.Single(folders.Stores);
        FolderView target = store.Folders.FirstOrDefault(f => !f.Path.Contains('/') && (f.Items ?? 0) > 0)
            ?? store.Folders.First(f => !f.Path.Contains('/'));
        string expectedPath = "\\\\" + Hub + "\\" + target.Path.Replace('/', '\\');

        GotoFolderOutcome outcome = Service.GotoFolder(target.FolderId);
        Assert.True(outcome.Displayed);
        Assert.Equal(target.FolderId, outcome.FolderId);
        Assert.Equal(target.Path, outcome.Folder);
        Assert.Equal(expectedPath, outcome.ExplorerFolderPath, ignoreCase: true);

        // Checked through a second COM client, which for a moment can see no active window right after the first one of
        // an Outlook without windows opened.
        ComExplorerState? state = null;
        string? error = null;
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(ExplorerSettleSeconds);
        while (wait.HasTimeLeft)
        {
            state = _fixture.VerifySession.TryGetActiveExplorerState(out error);
            if (state?.CurrentFolderPath != null
                && string.Equals(state.CurrentFolderPath, expectedPath, StringComparison.OrdinalIgnoreCase))
            {
                break;
            }

            Thread.Sleep(500);
        }

        Assert.True(state != null, $"active explorer state unavailable: {error}");
        Assert.Equal(expectedPath, state!.CurrentFolderPath, ignoreCase: true);
        _output.WriteLine($"goto_folder ok: folderPathMatches=true windowState={state.WindowState}");

        // Without a folder it goes to the hub's Inbox, or its root.
        GotoFolderOutcome defaultOutcome = Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));
        Assert.True(defaultOutcome.Displayed);
        Assert.False(string.IsNullOrEmpty(defaultOutcome.ExplorerFolderPath));
        Assert.StartsWith("\\\\" + Hub, defaultOutcome.ExplorerFolderPath!, StringComparison.OrdinalIgnoreCase);
        _output.WriteLine("goto_folder default (Inbox) ok");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "GeneratedPopulation")]
    public void OpenInOutlook_HubMail_InspectorForRightEntryIdThenClosedByTest()
    {
        // A mail that was read already where there is one, because showing an unread mail can mark it as read.
        List<HitSummary> hits = Service.SearchWhenReady(new SearchRequest
        {
            IndexOnly = true,
            StoreId = LiveIds.StoreId(Service, Hub),
            IncludeAttachmentHits = false,
            Top = 20,
        }).Hits.Where(h => !string.IsNullOrEmpty(h.Subject) && !HubCorpus.IsTestArtifact(h.Subject)).ToList();
        Assert.True(hits.Count > 0, "no hub hits to display");
        HitSummary hit = hits.FirstOrDefault(h => h.IsRead == true) ?? hits[0];

        HashSet<string> baseline = new(
            _fixture.VerifySession.GetOpenInspectors().Where(i => i.EntryId != null).Select(i => i.EntryId!),
            StringComparer.OrdinalIgnoreCase);
        _output.WriteLine($"baseline inspectors={baseline.Count}");

        OpenInOutlookOutcome outcome = Service.OpenInOutlook(hit.Id);
        Assert.True(outcome.Displayed);
        Assert.True(outcome.EntryId.Length >= 48, "open_in_outlook must report the real EntryID");

        try
        {
            ComInspectorInfo? inspector = PollForInspector(outcome.EntryId, present: true, TimeSpan.FromSeconds(15));
            Assert.True(inspector != null, "no Inspector appeared for the displayed EntryID within 15 s");
            Assert.False(baseline.Contains(outcome.EntryId), "test item was already open before the test");
            _output.WriteLine($"inspector ok: entryIdMatches=true itemClass={inspector!.ItemClass}");
        }
        finally
        {
            // The test closes the window it opened, without saving (olDiscard).
            bool closed = _fixture.VerifySession.TryCloseInspectorByEntryId(outcome.EntryId, out string? closeError);
            _output.WriteLine($"inspector close requested: ok={closed} err={closeError ?? "-"}");
        }

        ComInspectorInfo? stillOpen = PollForInspector(outcome.EntryId, present: false, TimeSpan.FromSeconds(10));
        Assert.True(stillOpen == null, "Inspector still open after the test closed it");
        _output.WriteLine("inspector closed and gone");
    }

    [Fact]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "GeneratedPopulation")]
    public void ShowSearchResults_ScopeFeatureTest_AndHubScopedScreenshot()
    {
        // The window goes to the hub first: the narrower scopes then search the hub alone, and the picture shows nothing else.
        Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));

        // All four scopes, with a word that no mail holds, so that nothing of another mailbox comes on the screen.
        const string nonsense = "OutlookAiMcpNoSuchTerm7391";
        var findings = new List<string>();
        bool currentFolderWorks = false;
        foreach (string scope in new[] { "current_folder", "subfolders", "all_folders", "all_outlook" })
        {
            try
            {
                ShowSearchResultsOutcome probe = Service.ShowSearchResults(nonsense, scope);
                findings.Add($"{scope}=ok(displayed={probe.Displayed})");
                currentFolderWorks |= scope == "current_folder";
            }
            catch (Exception ex) when (ex is not Xunit.Sdk.XunitException)
            {
                findings.Add($"{scope}=FAIL({ex.GetType().Name}:{ex.Message})");
            }

            Thread.Sleep(400);
            _fixture.VerifySession.TryClearSearch(out _);
            Thread.Sleep(200);
        }

        _output.WriteLine("olSearchScope feature test: " + string.Join(" ", findings));
        Assert.True(currentFolderWorks, "olSearchScopeCurrentFolder must work: " + string.Join(" ", findings));

        // For the picture a word of the hub's own mails, so that the list is not empty. The navigation pane and the
        // to-do bar are hidden first, so that nothing outside the hub is in it, and shown again afterwards.
        IReadOnlyList<string> ranked = HubCorpus.RankedCleanTerms(_fixture.TestHubCorpus);
        Assert.True(ranked.Count > 0, "no corpus term derivable from the hub store");
        string term = ranked[0];
        _output.WriteLine($"screenshot query term='{term}' (hub corpus, matches>=1)");

        bool? navWasVisible = _fixture.VerifySession.TryGetExplorerPaneVisible(OlNavigationPane, out _);
        bool? todoWasVisible = _fixture.VerifySession.TryGetExplorerPaneVisible(OlToDoBar, out _);
        if (navWasVisible == true)
        {
            _fixture.VerifySession.TrySetExplorerPaneVisible(OlNavigationPane, false, out _);
        }

        if (todoWasVisible == true)
        {
            _fixture.VerifySession.TrySetExplorerPaneVisible(OlToDoBar, false, out _);
        }

        try
        {
            ShowSearchResultsOutcome shown = Service.ShowSearchResults(term, "current_folder", storeId: LiveIds.StoreId(Service, Hub));
            Assert.True(shown.Displayed);
            Assert.Equal("current_folder", shown.Scope);
            _output.WriteLine($"show_search_results ok: captionPresent={shown.ExplorerCaption != null} folderPresent={shown.ExplorerFolderPath != null}");

            // Outlook fills the list a while after the call returned. Then what COM can see of the search is written down.
            Thread.Sleep(4000);
            ComExplorerState? searchState = _fixture.VerifySession.TryGetActiveExplorerState(out _);
            _output.WriteLine($"post-search explorer: folderName='{searchState?.CurrentFolderName}' (search-results view swap observable={searchState?.CurrentFolderName != null})");

            // The test does not need the picture: none is written when it cannot be proven to be of Outlook's own window.
            try
            {
                string path = ScreenCapture.CaptureOutlookWindow(
                    searchState?.Caption,
                    _fixture.ScreenshotsDirectory,
                    $"phase3-show-search-results-{DateTime.Now:yyyyMMdd-HHmmss}.png");

                var file = new FileInfo(path);
                Assert.True(file.Exists, "screenshot file must exist");
                Assert.True(file.Length > 0, "screenshot file must be non-empty");
                _output.WriteLine($"screenshot saved: {path} bytes={file.Length}");
            }
            catch (ScreenCaptureSkippedException ex)
            {
                _output.WriteLine($"S5 evidence skipped (no polluted capture written): {ex.Message}");
            }
        }
        finally
        {
            _fixture.VerifySession.TryClearSearch(out _);
            if (navWasVisible == true)
            {
                _fixture.VerifySession.TrySetExplorerPaneVisible(OlNavigationPane, true, out _);
            }

            if (todoWasVisible == true)
            {
                _fixture.VerifySession.TrySetExplorerPaneVisible(OlToDoBar, true, out _);
            }
        }
    }

    private ComInspectorInfo? PollForInspector(string entryId, bool present, TimeSpan timeout) =>
        LiveDraftChecks.PollForInspector(_fixture.VerifySession, entryId, present, timeout);
}
