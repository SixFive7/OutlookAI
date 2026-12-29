using System.Data.OleDb;
using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using OutlookAI.McpServer.Tests.T3;
using OutlookAI.Testbed.SearchScope;
using Xunit;
using Xunit.Abstractions;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The repairs of a refused search (question 260), each from the search that works to the search that works again, on the indexed
/// test guest: Windows Search is broken on purpose by the guest's own service (<see cref="SearchGuest"/>), and every step after
/// that is the product's. A guest that did not get into the state fails the test with that, never as a repair that did not work.
/// <para>
/// What these do not show: a yes to the prompt of Windows for administrator rights, which nobody at a guest could give, so Windows is
/// set to give the rights without it (<c>Testbed/guest/Set-SearchRepairTestState.ps1</c>), but in the one test where the prompt is
/// left unanswered; and that eight minutes is the right
/// time after which an index is called stuck, which was measured (<c>Docs/research/q260-search-truth</c>, section 3).
/// </para>
/// </summary>
[Collection(LiveCollections.SearchRepairs)]
[TestCaseOrderer("OutlookAI.McpServer.Tests.T2.SearchRepairOrder", "OutlookAI.McpServer.Tests")]
[Trait("Category", "Live")]
public sealed class LiveSearchRepairTests
{
    private const string NothingShown = ", so this says nothing about the repair";

    /// <summary>A few searches after a repair can be refused while Windows Search takes in what it missed.</summary>
    private static readonly TimeSpan CatchesUpWithin = TimeSpan.FromMinutes(10);

    private readonly LiveSearchRepairFixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly Stopwatch _clock = Stopwatch.StartNew();

    public LiveSearchRepairTests(LiveSearchRepairFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    public void R1_AServiceThatDoesNotRun_IsStarted_WithoutAQuestionFromWindows()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        using MailService service = LiveMailServices.CreateDefault();
        NotedSearchService windows = Noted(service);
        SearchRequest question = InTheHub(service, _fixture.Settings.ProbeTerm);
        SearchOutcome before = Healthy(service, question);
        Assert.NotEmpty(before.Hits);

        StopTheService();
        AskedSearch refused = Ask(service, question);
        Assert.True(refused.Reason == "windowsSearchDoesNotRun", refused.Describe());
        Assert.StartsWith(SearchRefusalTexts.Opening, refused.Refused!.Message, StringComparison.Ordinal);
        Assert.Null(refused.Refused.Refusal.LeaveOut);
        SearchFixRequest repair = RequestOf(refused.Refused.Refusal.Repair, SearchFixNames.RestartWindowsSearch);

        // Held back it only looks, and neither the refused search nor that look started the service.
        HeldBack(service, repair);
        Assert.Empty(windows.Did);
        Assert.Equal("stopped", CatalogAsks.Read(askCatalog: false).Service);

        SearchFixOutcome done = Fix(service, repair);
        Say("the product's way: " + string.Join("; ", windows.Did));
        Assert.Equal("done", done.Status);
        Assert.Equal(new[] { nameof(IWindowsSearchService.StartByAsking) }, windows.Did);
        Assert.Equal("running", OnceStarted());

        // As an agent asks: the search waits for what comes by itself, and is asked again only where it says "Search again later.".
        SearchOutcome after = service.SearchWhenReady(question);
        Say("answered again, " + after.Hits.Count + " mail(s)");
        Assert.Equal(before.Hits.Count, after.Hits.Count);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    public async Task R2_TheSame_AsAnAgentSeesItThroughTheServer()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(20), outlookReachingTools: McpStdioClient.OutlookReachingToolsAllowed);
        var question = new { query = _fixture.Settings.ProbeTerm, store_id = WireIds.StoreId(Hub), top = 5 };
        int before = (await client.CallWhenReadyAsync("search", question)).GetProperty("hits").GetArrayLength();
        Assert.True(before > 0, "the search found nothing before anything was broken" + NothingShown);

        StopTheService();
        JsonElement refused = await client.CallToolAsync("search", question);
        Say("search: " + refused.GetProperty("error").GetProperty("message").GetString());
        Assert.Equal("windowsSearchDoesNotRun", refused.GetProperty("refused").GetProperty("reason").GetString());

        // What the refusal hands over is passed on as it stands.
        JsonElement repair = refused.GetProperty("refused").GetProperty("repair");
        Assert.True(repair.GetProperty("needsUsersYes").GetBoolean());
        string tool = repair.GetProperty("tool").GetString()!;
        JsonElement held = (await client.CallToolAsync(tool, repair.GetProperty("arguments"))).GetProperty("error");
        Say("fix_search: " + held.GetProperty("message").GetString());
        Assert.Equal(HeldBackException.ErrorType, held.GetProperty("type").GetString());
        Assert.Equal("stopped", CatalogAsks.Read(askCatalog: false).Service);

        JsonElement done = await client.CallToolAsync(tool, repair.GetProperty("arguments"));
        Say("fix_search, the same call again: " + done.GetProperty("message").GetString());
        Assert.Equal("done", done.GetProperty("status").GetString());
        Assert.Equal("running", OnceStarted());

        Assert.Equal(before, (await client.CallWhenReadyAsync("search", question)).GetProperty("hits").GetArrayLength());
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "Transport")]
    public void R3_AMailWindowsCannotRead_IsMovedAside_SearchesAnswer_AndMoveMailPutsItBack()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        Assert.True(LiveNotSearchableFolder.Find(Hub) == null, "the hub has a folder '" + NotSearchableFolder.Name + "' already, and this test would remove it" + NothingShown);
        using MailService service = LiveMailServices.CreateDefault();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        List<string> rules = new();
        try
        {
            SearchRequest ofTheRun = InTheHub(service, _fixture.RunMarker);
            AtRest();
            _ = Healthy(service, ofTheRun);

            // New mail is read from Outlook itself and never counts as unreadable, so three of these were sent and came in hours ago, the first one longest.
            DateTime?[] hoursAgo = { DateTime.UtcNow.AddHours(-9), DateTime.UtcNow.AddHours(-8), DateTime.UtcNow.AddHours(-7) };
            Submit("aside", 4, sentUtc: i => i < hoursAgo.Length ? hoursAgo[i] : null);
            string folderId = LiveIds.EnsureTestFolder(service, Hub, LiveOutlookTestMailer.TestFolderNamePrefix + "Aside");
            List<string> ids = Arrived("aside", 4);
            for (int i = 0; i < hoursAgo.Length; i++)
            {
                LiveOutlookTestMailer.SetTimeReceived(Hub, ids[i], _fixture.RunMarker, hoursAgo[i]!.Value);
            }

            Move(service, ids.Take(3), folderId);
            SearchRequest inTheFolder = new() { Query = _fixture.RunMarker, FolderId = folderId, Top = 50 };
            Assert.Equal(3, MailsIn(Healthy(service, inTheFolder)).Count);

            (SearchRequest question, SearchRefusedException refused) = LeaveOneOut(service, scope, inTheFolder, rules);
            Assert.StartsWith(SearchRefusalTexts.Opening, refused.Message, StringComparison.Ordinal);
            SearchFixRequest repair = RequestOf(refused.Refusal.Repair, SearchFixNames.MoveUnreadableMail);
            Assert.Equal(question.FolderId, repair.FolderId);
            AskedSearch whole = Ask(service, ofTheRun);
            Assert.True(whole.Reason == "unreadableMails", whole.Describe());

            // The call is sent again only once every mail it covers is shown to be this run's own, and never with words: those
            // would cover a mail that went missing a moment later, where the same call is then held back anew.
            IReadOnlyList<MissingMailView> mails = new MoveUnreadableMail(service).Plan(repair).Mails!;
            RequireOwn(mails, refused.Refusal.MailsInAll);
            string would = HeldBack(service, repair, mails);
            Assert.StartsWith(SearchRefusalTexts.Count(mails.Count, "mail") + " in ", would, StringComparison.Ordinal);
            Assert.True(would.Contains(": " + SearchRefusalTexts.Named(mails) + ".", StringComparison.Ordinal), "the call was held back over other mails than were just looked up" + NothingShown);
            Assert.Null(LiveNotSearchableFolder.Find(Hub));
            LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Move, SearchFixNames.MoveUnreadableMail);
            LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Folder, SearchFixNames.MoveUnreadableMail);
            SearchFixOutcome done = Fix(service, repair);
            Assert.Equal("done", done.Status);
            Assert.Equal(mails.Count, done.Moved!.Count);
            string aside = Assert.IsType<string>(LiveNotSearchableFolder.Find(Hub));
            Assert.All(done.Moved, m => Assert.Equal(aside, ParentOf(m.Id!), ignoreCase: true));

            // Searches answer for the rest at once. A mail that was moved has a new address, and Windows Search can read it there.
            SearchOutcome answered = Healthy(service, ofTheRun);
            Assert.Contains(answered.Hits, h => done.Moved.All(m => m.Subject != h.Subject));
            RequireFoundOrNamed(answered, done.Moved);
            AskedSearch later = AskUntil(service, ofTheRun, a => a.Answer != null && MailsIn(a.Answer).Count(StandsApart) == done.Moved.Count, TimeSpan.FromMinutes(2));
            RequireFoundOrNamed(later.Answer ?? Healthy(service, ofTheRun), done.Moved);

            // move_mail puts each back, by what the repair answered.
            foreach (SearchFixMovedMail moved in done.Moved)
            {
                string back = Assert.Single(Move(service, new[] { moved.Id! }, moved.FromFolderId!));
                Assert.True(OutlookIds.TryDecodeFolderId(question.FolderId!, "folder_id", out string from, out _));
                Assert.Equal(from, ParentOf(back), ignoreCase: true);
            }

            AskedSearch next = AskUntil(service, ofTheRun, a => a.Answer != null || a.Reason == "unreadableMails", CatchesUpWithin);
            if (next.Answer == null)
            {
                // Windows Search may go on failing on the mail, and that is no fault of the repair's.
                Assert.True(next.Reason == "unreadableMails", next.Describe());
                RequireOwn(next.Refused!.Refusal.Mails, next.Refused.Refusal.MailsInAll);
                Say("NOT SHOWN: a search that finds the mail again. Windows Search still lacks it where it was put back.");
                return;
            }

            Assert.All(done.Moved, m => Assert.Contains(next.Answer.Hits, h => h.Subject == m.Subject));
            Assert.DoesNotContain(next.Answer.Advice ?? Array.Empty<string>(), a => a.Contains(NotSearchableFolder.Name, StringComparison.Ordinal));
        }
        finally
        {
            Say("let go: " + SearchServiceRequests.Ask("hang-off"));
            rules.ForEach(r => Say("rule taken away: " + CatalogAsks.Code(CrawlScope.RemoveUserRule(r))));
            if (LiveNotSearchableFolder.Find(Hub) is string made)
            {
                LiveNotSearchableFolder.Remove(Hub, made, _fixture.RunMarker);
            }

            _fixture.CleanUpHub();
        }

        Assert.Null(LiveNotSearchableFolder.Find(Hub));
    }

    /// <summary>
    /// New mail is read from Outlook, so searches answer while the index lacks it. What the index alone has is the text of its attachments: the answer
    /// says that this was not searched, and the search has the mail read again. Here the program that fetches mails is ended while it is at them, as
    /// when it crashes. A mail Windows Search was told to forget is another matter: reading its address again did not bring one back (<c>R3</c>).
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "Transport")]
    public void R3b_NewMailsThatWerePassedOver_AreReadAgain_WhileSearchesAnswer()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        using MailService service = LiveMailServices.CreateDefault();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        try
        {
            SearchRequest ofTheRun = InTheHub(service, _fixture.RunMarker);
            ofTheRun.Top = 100;
            AtRest();
            _ = Healthy(service, ofTheRun);
            int mails = PassOver(scope);

            AskedSearch asked = AskUntil(service, ofTheRun, SaysReadAgain, TimeSpan.FromMinutes(4));
            Say("the index writes " + InFrontOfTheIds(EntriesOf(scope, "again*")) + " in front of a mail's id");
            Assert.True(SaysReadAgain(asked), asked.Describe());
            Assert.Equal(mails, MailsIn(asked.Answer!).Count);
            var clock = Stopwatch.StartNew();
            while (EntriesOf(scope, "again*").Count < mails && clock.Elapsed < MailsReadAgain.Time)
            {
                Thread.Sleep(TimeSpan.FromSeconds(1));
            }

            int held = EntriesOf(scope, "again*").Count;
            Say("the index holds " + held + " of " + mails + ", " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s after the answer that said so");
            Assert.Equal(mails, held);

            AskedSearch whole = AskUntil(service, ofTheRun, a => a.Answer != null && !SaysNotSearched(a), TimeSpan.FromMinutes(2));
            Assert.True(whole.Answer != null && !SaysNotSearched(whole), whole.Describe());
            Assert.Equal(mails, MailsIn(whole.Answer!).Count);
        }
        finally
        {
            Say("let go: " + SearchServiceRequests.Ask("hang-off"));
            _fixture.CleanUpHub();
        }

        static bool SaysNotSearched(AskedSearch asked) =>
            asked.Answer?.Advice?.Any(a => a.StartsWith("The text inside the attachments of ", StringComparison.Ordinal)) == true;

        static bool SaysReadAgain(AskedSearch asked) =>
            SaysNotSearched(asked) && asked.Answer!.Advice!.Any(a => a.Contains(" Windows Search passed over ", StringComparison.Ordinal));
    }

    /// <summary>The first four bytes of the last part of these addresses, each once.</summary>
    private static string InFrontOfTheIds(IReadOnlyList<string> urls) => string.Join(" and ", urls
        .Select(url => EntryIdCodec.TryDecodeEncodedBytes(url[(url.LastIndexOf('/') + 1)..], out byte[] tail) ? Convert.ToHexString(tail[..4]) : "no id")
        .Distinct());

    /// <summary>
    /// Has Windows Search pass over new mails: the program that fetches them is ended again and again while they come in, which left out five or six of
    /// twelve in each of three rounds (measured, <c>Docs/research/q260-search-truth</c>, section 3). How many mails of the run there are then.
    /// </summary>
    private int PassOver(string scope)
    {
        const int InARound = 12;
        for (int round = 1; round <= 3; round++)
        {
            string label = "again" + (char)('a' + round - 1);
            Say(SearchGuest.Do("end-protocol-often"));

            // The first one is long and keeps the fetcher at work while the others come in behind it.
            Submit(label, InARound, words: i => i == 0 ? 100 : 1);
            _ = Arrived(label, InARound);
            AtRest(TimeSpan.FromSeconds(40));
            Say(SearchGuest.Do("hang-off"));
            int held = EntriesOf(scope, "again*").Count;
            Say("round " + round + ": the index holds " + held + " of " + (round * InARound) + " mails");
            if (held < round * InARound)
            {
                return round * InARound;
            }
        }

        throw new XunitException("Windows Search passed over no mail in three rounds" + NothingShown);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "GeneratedPopulation")]
    public void R4_AStuckIndex_IsRestarted_WithTheServicesThatDependOnIt()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        DependentTestServices.Require();
        using MailService service = LiveMailServices.CreateDefault();
        TimeSpan ahead = TimeSpan.Zero;
        service.SearchCheckClock = () => MonotonicClock.UtcNow + ahead;
        NotedSearchService windows = Noted(service);
        SearchRequest question = InTheHub(service, _fixture.Settings.ProbeTerm);
        int hits = Healthy(service, question).Hits.Count;
        try
        {
            DependentTestServices.LetStart(true);
            DependentTestServices.Start(DependentTestServices.Follows);
            DependentTestServices.Start(DependentTestServices.Refuses);
            DependentTestServices.LetStart(false);

            AskedSearch refused = CalledStuck(service, question, () => ahead += WindowsSearchWatch.StuckAfter + TimeSpan.FromMinutes(1));
            Assert.StartsWith(SearchRefusalTexts.Opening, refused.Refused!.Message, StringComparison.Ordinal);
            Assert.Null(refused.Refused.Refusal.LeaveOut);
            SearchFixRequest repair = RequestOf(refused.Refused.Refusal.Repair, SearchFixNames.RestartWindowsSearch);

            int? stuck = SearchGuest.Indexer();
            HeldBack(service, repair);
            Assert.Empty(windows.Did);
            Assert.Equal(stuck, SearchGuest.Indexer());

            SearchFixOutcome done = Fix(service, repair);
            Say("the product's way: " + string.Join("; ", windows.Did) + "; the indexer was process " + stuck + " and is " + SearchGuest.Indexer());
            if (SearchGuest.Indexer() == stuck)
            {
                Say("what Windows says to that: " + SearchGuest.WhyItDidNotStop(stuck));
            }

            Assert.Equal(new[] { nameof(IWindowsSearchService.Restart) + " " + ServiceRestart.Restarted }, windows.Did);
            Assert.NotNull(SearchGuest.Indexer());
            Assert.NotEqual(stuck, SearchGuest.Indexer());

            // Of the two services that went down with it one runs again, and the other is named.
            Assert.True(DependentTestServices.Runs(DependentTestServices.Follows), DependentTestServices.Follows + " does not run again");
            Assert.False(DependentTestServices.Runs(DependentTestServices.Refuses));
            Assert.Equal("partly_done", done.Status);
            Assert.Contains("these are not seen to run again: " + DependentTestServices.Refuses + ".", done.Message, StringComparison.Ordinal);
            Assert.DoesNotContain(DependentTestServices.Follows, done.Message, StringComparison.Ordinal);

            // A mail whose reader hung can stay out for good (measured): the search then names it, and the restart has done its work.
            AskedSearch after = AskUntil(service, question, a => a.Answer != null || a.Reason == "unreadableMails", CatchesUpWithin);
            if (after.Answer == null)
            {
                Assert.True(after.Reason == "unreadableMails", after.Describe());
                RequireOwn(after.Refused!.Refusal.Mails, after.Refused.Refusal.MailsInAll);
                Say("the restart did not bring back the mail whose reader hung; without it:");
                _fixture.CleanUpHub();
                after = AskUntil(service, question, a => a.Answer != null, CatchesUpWithin);
            }

            Assert.True(after.Answer != null, after.Describe());
            Assert.Equal(hits, after.Answer!.Hits.Count);
        }
        finally
        {
            Say("let go: " + SearchServiceRequests.Ask("hang-off"));
            DependentTestServices.LetStart(true);
            _fixture.CleanUpHub();
        }
    }

    /// <summary>
    /// Windows asks for the rights, and nobody is there. Its prompt is on a screen of its own, which no program of the user can read or answer, so what is
    /// watched is the program that shows it, and that it goes by itself.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    public async Task R4b_WhenNobodyAnswersWindowsQuestionForRights_NothingIsChanged_AndTheRepairSaysSo()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        DependentTestServices.Require();
        using MailService service = LiveMailServices.CreateDefault();
        TimeSpan ahead = TimeSpan.Zero;
        service.SearchCheckClock = () => MonotonicClock.UtcNow + ahead;
        NotedSearchService windows = Noted(service);
        SearchRequest question = InTheHub(service, _fixture.Settings.ProbeTerm);
        int hits = Healthy(service, question).Hits.Count;
        try
        {
            AskedSearch refused = CalledStuck(service, question, () => ahead += WindowsSearchWatch.StuckAfter + TimeSpan.FromMinutes(1));
            SearchFixRequest repair = RequestOf(refused.Refused!.Refusal.Repair, SearchFixNames.RestartWindowsSearch);
            Assert.Contains("the person at this PC has to say yes to that too", HeldBack(service, repair), StringComparison.Ordinal);
            int? stuck = SearchGuest.Indexer();

            Say(SearchGuest.Do("ask-for-rights"));
            Stopwatch stood = Stopwatch.StartNew();
            Task<SearchFixRefusedException> asked = Task.Run(() => Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(repair)));
            bool shown = false;
            while (!asked.IsCompleted && stood.Elapsed < TimeSpan.FromMinutes(5))
            {
                shown |= HealthReporting.TryIsProcessRunning("consent") == true;
                await Task.Delay(TimeSpan.FromMilliseconds(250));
            }

            Assert.True(asked.IsCompleted, "the prompt still stands after five minutes");
            SearchFixRefusedException said = await asked;
            Say("after " + stood.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s, Windows' prompt was " + (shown ? "there" : "NOT seen") + ": "
                + said.Reason + ": " + said.Message + " (" + string.Join("; ", windows.Did) + ")");
            Assert.True(shown, "Windows showed no prompt" + NothingShown);
            Assert.Equal("promptRefused", said.Reason);
            Assert.StartsWith("Nothing was changed: ", said.Message, StringComparison.Ordinal);
            Assert.Equal(stuck, SearchGuest.Indexer());
        }
        finally
        {
            Say(SearchServiceRequests.Ask("give-rights") + "; let go: " + SearchServiceRequests.Ask("hang-off"));
            _fixture.CleanUpHub();
        }

        AskedSearch after = AskUntil(service, question, a => a.Answer != null, CatchesUpWithin);
        Assert.True(after.Answer != null, after.Describe());
        Assert.Equal(hits, after.Answer!.Hits.Count);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "GeneratedPopulation")]
    public void R5_AMailboxWindowsLeavesOut_IsNamedInEveryAnswer_AndTakesPartAgain()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        using MailService service = LiveMailServices.CreateDefault();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        string hubId = LiveIds.StoreId(service, Hub);
        SearchRequest everywhere = new() { Query = _fixture.Settings.ProbeTerm, Top = 10 };
        AtRest();
        Assert.True(Healthy(service, everywhere).NotSearched is not { Count: > 0 }, "a mailbox was left out of searches before this test" + NothingShown);
        SearchRequest inTheHub = InTheHub(service, _fixture.Settings.ProbeTerm);
        int hits = Healthy(service, inTheHub).Hits.Count;
        string large = Largest();
        try
        {
            Say(SearchGuest.LeaveOut(scope));
            AskedSearch refused = Ask(service, everywhere);
            Assert.True(refused.Reason == "leftOutOfWindowsSearch", refused.Describe());
            Assert.Equal(Hub, refused.Refused!.Refusal.Store, ignoreCase: true);
            Assert.Null(refused.Refused.Refusal.Repair);
            SearchFixRequest leaveOut = RequestOf(refused.Refused.Refusal.LeaveOut, SearchFixNames.LeaveMailboxOut);
            Assert.Equal(hubId, leaveOut.StoreId);

            HeldBack(service, leaveOut);
            Assert.True(Ask(service, everywhere).Reason == "leftOutOfWindowsSearch", "the call that was held back changed what a search says");
            Assert.Equal("done", Fix(service, leaveOut).Status);

            // The rest is answered for, and every answer names it; a search of the hub alone has nothing to answer.
            RequireNamedAsNotSearched(Healthy(service, everywhere), hubId);
            Assert.Equal("leftOut", Ask(service, InTheHub(service, _fixture.Settings.ProbeTerm)).Reason);

            // Taken back by hand while Windows Search still leaves it out, it is refused again as before.
            Assert.Equal("done", Fix(service, new SearchFixRequest { Fix = SearchFixNames.LeaveMailboxOut, StoreId = hubId, Undo = true }).Status);
            refused = Ask(service, everywhere);
            Assert.True(refused.Reason == "leftOutOfWindowsSearch", refused.Describe());

            // Taken in again its mail stays out: nothing is wrong with a mail then, and what is said to help is a rebuild.
            LiveWaitBudget leaving = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
            while (IndexAsks.CountedByTheIndex(scope).Values.Sum() > 0)
            {
                Assert.True(leaving.HasTimeLeft, "Windows Search still holds mail of the mailbox it leaves out" + NothingShown);
                Thread.Sleep(TimeSpan.FromSeconds(1));
            }

            Say(SearchGuest.TakeIn(scope));
            refused = AskUntil(service, inTheHub, a => a.Answer != null || a.Reason != "behind", TimeSpan.FromMinutes(6));
            Assert.True(refused.Reason == "notInTheIndex", refused.Describe());
            Assert.Contains("A rebuild of the index brings it in: ", refused.Refused!.Message, StringComparison.Ordinal);
            Assert.Null(refused.Refused.Refusal.Repair);

            // Left out on the user's own words this time, it comes back by itself once the index holds it.
            leaveOut = RequestOf(refused.Refused.Refusal.LeaveOut, SearchFixNames.LeaveMailboxOut);
            leaveOut.UserDirection = "Leave out what cannot be searched, do not ask me.";
            Assert.Equal("done", Fix(service, leaveOut).Status);
            Assert.Equal("leftOut", Ask(service, inTheHub).Reason);

            // The rebuild that was named, without the largest mailbox: with that one it takes hours here.
            Say("the largest: " + SearchGuest.LeaveOut(large));
            Assert.True(BuildAgain(service, inTheHub, hits, exceptAt: large, TimeSpan.FromMinutes(10), TimeSpan.FromMinutes(20)), "the rebuild did not bring every mailbox back");
            Assert.DoesNotContain(service.LeftOut.Read(), m => string.Equals(m.Name, Hub, StringComparison.OrdinalIgnoreCase));
        }
        finally
        {
            foreach (LeftOutMailbox mark in service.LeftOut.Read().Where(m => string.Equals(m.Name, Hub, StringComparison.OrdinalIgnoreCase)).ToList())
            {
                Say("taken back at the end: " + service.LeftOut.TakeBack(mark.StoreEntryId));
            }

            Say(SearchGuest.TakeIn(scope));
            Say("the largest: " + SearchGuest.TakeIn(large));
        }
    }

    /// <summary>Where the index holds the most mail beside the hub's.</summary>
    private string Largest() => Whole().Where(m => !string.Equals(m.Key, Hub, StringComparison.OrdinalIgnoreCase)).MaxBy(m => m.Value.Mails).Value.Place;

    /// <summary>
    /// Throws the index away, as Rebuild in Indexing Options does, and watches it until it holds as many mails of each mailbox as before and
    /// <paramref name="question"/> is answered. The mailbox at <paramref name="exceptAt"/> is not waited for. Outlook is started anew once, when one of them
    /// has nothing after <paramref name="patience"/>. An answer has all its <paramref name="hits"/>, or it came too early. Whether the index was whole
    /// again within <paramref name="atMost"/>.
    /// </summary>
    private bool BuildAgain(
        MailService service, SearchRequest question, int hits, string? exceptAt, TimeSpan patience, TimeSpan atMost, List<SearchRefusal>? refusals = null)
    {
        Dictionary<string, (string Place, int Mails)> whole = Whole();
        List<string> awaited = whole.Where(m => m.Value.Place != exceptAt).Select(m => m.Key).ToList();
        CrawlScope.ResetCatalog();
        Say("the index was thrown away, as Rebuild in Indexing Options does");
        var clock = Stopwatch.StartNew();
        var fewer = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        TimeSpan said = -TimeSpan.FromMinutes(1);
        string last = string.Empty;
        bool startedAnew = false;
        while (true)
        {
            Dictionary<string, int?> held = whole.ToDictionary(m => m.Key, m => MailsAt(m.Value.Place), StringComparer.OrdinalIgnoreCase);
            fewer.UnionWith(held.Where(h => h.Value < whole[h.Key].Mails).Select(h => h.Key));
            AskedSearch asked = AskedSearch.Of(service, question);
            if (asked.Refused != null)
            {
                refusals?.Add(asked.Refused.Refusal);
            }

            string now = string.Join(", ", held.Select(h => h.Key + " " + (h.Value?.ToString(CultureInfo.InvariantCulture) ?? "?") + " of " + whole[h.Key].Mails))
                + " | " + StateOfWindowsSearch() + " | a search " + (asked.Refused == null ? "answers, " + asked.Answer!.Hits.Count + " hit(s)" : "is refused, " + asked.Reason);
            if (clock.Elapsed - said >= TimeSpan.FromSeconds(now == last ? 60 : 5))
            {
                Say("  +" + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s | " + now + " | Outlook took "
                    + OutlookProcesses.InThisSession().Sum(p => p.TotalProcessorTime.TotalSeconds).ToString("0.0", CultureInfo.InvariantCulture) + " s of processor");
                (last, said) = (now, clock.Elapsed);
            }

            // The old entries can be there for a moment longer, and an answer from them is one of before.
            Assert.True(asked.Answer == null || asked.Answer.Hits.Count == hits, "an answer lacks hits: " + asked.Describe());
            bool all = awaited.All(name => fewer.Contains(name) && held[name] >= whole[name].Mails);
            if ((all && asked.Answer != null) || clock.Elapsed > atMost)
            {
                Say("every mailbox that was waited for is " + (all ? string.Empty : "NOT ") + "whole again after "
                    + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s, " + (startedAnew ? "with a new start of Outlook" : "with Outlook running on"));
                return all && asked.Answer != null;
            }

            if (!startedAnew && clock.Elapsed > patience && awaited.Any(name => held[name] is null or 0))
            {
                startedAnew = true;
                Say("a mailbox still has nothing in the index; Outlook closed and started again: "
                    + (LiveOutlookRestart.Restart(_fixture.Settings, "question 260's rebuilt index", Say)?.Describe() ?? "IT STOOD ASIDE"));
            }

            Thread.Sleep(TimeSpan.FromSeconds(3));
        }
    }

    /// <summary>Each mailbox the index holds, with its place there and its number of mails, as the first test that asks finds them.</summary>
    private Dictionary<string, (string Place, int Mails)> Whole()
    {
        if (_whole == null)
        {
            IndexSearchService index = IndexSearchService.CreateDefault(out _);
            _whole = _fixture.Settings.ExpectedStoreDisplayNames
                .Select(name => (Name: name, Place: LiveIndexScopes.Find(index, name)?.StorePrefix))
                .Where(m => m.Place != null)
                .ToDictionary(m => m.Name, m => (m.Place!, MailsAt(m.Place!) ?? 0), StringComparer.OrdinalIgnoreCase);
            Say("the index holds " + string.Join(", ", _whole.Select(m => m.Key + " " + m.Value.Mails)));
            Assert.True(_whole.Count > 1 && _whole.Values.All(m => m.Mails > 0), "the index does not hold every mailbox" + NothingShown);
        }

        return _whole;
    }

    private static Dictionary<string, (string Place, int Mails)>? _whole;

    /// <summary>How many mails the index holds there; null when it does not say, as in the moment it is thrown away.</summary>
    private static int? MailsAt(string place)
    {
        try
        {
            return IndexAsks.CountedByTheIndex(place).Values.Sum();
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or OleDbException)
        {
            return null;
        }
    }

    /// <summary>
    /// Built again, as a refusal tells the user to have it where nothing else brings a mailbox back, without the largest mailbox. Until the index holds the
    /// hub a search gives no hits, and says that time is what helps; then it gives every hit of before.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    public void R6_AnIndexThatIsBuiltAgain_GivesNoAnswer_BeforeItHoldsTheMailbox()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        using MailService service = LiveMailServices.CreateDefault();
        SearchRequest question = InTheHub(service, _fixture.Settings.ProbeTerm);
        int hits = Healthy(service, question).Hits.Count;
        Assert.True(hits > 0, "the search found nothing before the index was thrown away" + NothingShown);
        string large = Largest();
        try
        {
            Say("the largest: " + SearchGuest.LeaveOut(large));
            var refusals = new List<SearchRefusal>();
            Assert.True(
                BuildAgain(service, question, hits, exceptAt: large, TimeSpan.FromMinutes(10), TimeSpan.FromMinutes(20), refusals), "the rebuild did not bring every mailbox back");
            Assert.NotEmpty(refusals);
            Assert.All(refusals, r => Assert.Equal((true, null, null), (r.TimeHelps, r.Repair, r.LeaveOut)));
        }
        finally
        {
            Say("the largest: " + SearchGuest.TakeIn(large));
        }
    }

    /// <summary>
    /// The last one, because the index stays unfinished after it: the same with every mailbox, as a user has it. The largest is listed first and takes some
    /// 22 minutes to list here (measured, <c>Docs/research/q260-search-truth</c>, section 3), so it is the others that are waited for.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "GeneratedPopulation")]
    public void R7_AnIndexWithEveryMailbox_IsBuiltAgain()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        using MailService service = LiveMailServices.CreateDefault();
        SearchRequest question = InTheHub(service, _fixture.Settings.ProbeTerm);
        int hits = Healthy(service, question).Hits.Count;
        _ = BuildAgain(service, question, hits, exceptAt: Largest(), TimeSpan.FromMinutes(35), TimeSpan.FromMinutes(60));
    }

    /// <summary>The mailbox as an answer names it, and no hit of it.</summary>
    private void RequireNamedAsNotSearched(SearchOutcome answer, string storeId)
    {
        NotSearchedMailbox named = Assert.Single(answer.NotSearched!);
        Assert.Equal((storeId, "leftOutOfWindowsSearch"), (named.StoreId, named.Reason));
        Assert.DoesNotContain(answer.Hits, h => string.Equals(h.Store, Hub, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Has a search refuse because the index is stuck. The first fetcher of mails that comes stands still, which halts all of them
    /// for up to three minutes (measured), and the product's clock is moved on eight minutes between two looks in which nothing
    /// moved. So the eight minutes are the one thing here that is not real.
    /// </summary>
    private AskedSearch CalledStuck(MailService service, SearchRequest question, Action moveTheClockOn)
    {
        bool moved = false;
        for (int round = 1; round <= 3; round++)
        {
            Say(SearchGuest.Do("hang-protocol-once"));
            Submit("frozen" + (char)('a' + round), 3);
            LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
            string last = string.Empty;
            while (budget.HasTimeLeft)
            {
                CatalogReading now = CatalogAsks.Read();
                string key = now.Status + " " + now.Queue + " " + now.Items;
                bool stands = key == last && (now.Status != "IDLE" || now.Queue != "0/0/0");
                last = key;
                if (!stands)
                {
                    Thread.Sleep(TimeSpan.FromSeconds(3));
                    continue;
                }

                Say("nothing moved in 3 s: " + key);
                AskedSearch asked = Ask(service, question);
                Assert.True(moved || asked.Reason != "windowsSearchStuck", "it is called stuck before eight minutes went by: " + asked.Describe());
                moveTheClockOn();
                moved = true;
                asked = Ask(service, question);
                if (asked.Reason == "windowsSearchStuck")
                {
                    return asked;
                }
            }

            Say("round " + round + ": Windows Search did not stand still between two looks; " + SearchGuest.Do("hang-off"));
            _ = AskUntil(service, question, a => a.Answer != null || a.Reason == "unreadableMails", CatchesUpWithin);
        }

        throw new XunitException("Windows Search did not stand still long enough in three rounds" + NothingShown);
    }

    /// <summary>
    /// Has the index lack a mail of this run while Windows Search says it is done, by the first way that lasts. Windows Search takes
    /// from any program the word that a mail was deleted, and a rule that leaves one address out; a frozen fetcher left one mail out in
    /// some rounds (measured). A search has such a mail read again, which does not bring back one that Windows Search was told is gone. The
    /// question whose refusal names the mail, and that refusal.
    /// </summary>
    private (SearchRequest Question, SearchRefusedException Refused) LeaveOneOut(MailService service, string scope, SearchRequest inTheFolder, List<string> rules)
    {
        string url = AddressOf(scope, "aside1");
        bool lost = Lose(scope, url, "aside1");
        SearchRefusedException? refused = Unreadable(service, inTheFolder);
        if (refused == null)
        {
            if (lost)
            {
                Assert.Single(EntriesOf(scope, "aside1"));
                Say("the index has the mail back: the searches had it read again");
            }

            rules.Add(url);
            CrawlScope.SetUserRule(url, false, false, 0);
            Say("a rule that leaves out that one mail; taken in now " + CrawlScope.IncludedInCrawlScope(url)[0]);
            refused = Unreadable(service, inTheFolder);
        }

        if (refused != null)
        {
            return (inTheFolder, refused);
        }

        SearchRequest inTheInbox = new() { Query = _fixture.RunMarker, FolderId = LiveIds.FolderId(service, Hub, "Inbox"), Top = 50 };
        for (int round = 1; round <= 3; round++)
        {
            string label = "hung" + (char)('a' + round);
            Say("round " + round + ": " + SearchGuest.Do("hang-protocol-once"));
            Submit(label, 6);
            _ = Arrived(label, 6);

            // Windows gives the frozen fetcher up by itself and goes on without it; the mail it held can stay out.
            AskUntil(service, inTheInbox, a => a.Answer != null || a.Reason == "unreadableMails", CatchesUpWithin);
            Say(SearchGuest.Do("hang-off"));
            refused = Unreadable(service, inTheInbox);
            if (refused != null)
            {
                return (inTheInbox, refused);
            }
        }

        throw new XunitException("no way that was tried left a mail out of the index" + NothingShown);
    }

    /// <summary>Has the index lose one mail that is there: Windows Search takes from any program the word that it was deleted. Whether it did, within half a minute.</summary>
    private bool Lose(string scope, string url, string label)
    {
        Say("Windows Search told that a mail was deleted which is there: " + CatalogAsks.Notify(1, url));
        LiveWaitBudget leaving = LiveWaitBudget.OfSeconds(30);
        while (EntriesOf(scope, label).Count > 0 && leaving.HasTimeLeft)
        {
            Thread.Sleep(TimeSpan.FromSeconds(1));
        }

        bool lost = EntriesOf(scope, label).Count == 0;
        Say(lost ? "the index lost the mail" : "the index did not lose the mail");
        return lost;
    }

    /// <summary>
    /// The refusal that names an unreadable mail, or null when searches go on answering for longer than a new mail is given. It takes the 40 seconds of
    /// a change, the 130 of a mail that is read again, and a look before and after each.
    /// </summary>
    private SearchRefusedException? Unreadable(MailService service, SearchRequest question)
    {
        LiveWaitBudget inAll = LiveWaitBudget.Of(TimeSpan.FromMinutes(6));
        LiveWaitBudget answering = AnswersLongEnough();
        while (inAll.HasTimeLeft)
        {
            AskedSearch asked = Ask(service, question);
            if (asked.Reason == "unreadableMails")
            {
                RequireOwn(asked.Refused!.Refusal.Mails, asked.Refused.Refusal.MailsInAll);
                return asked.Refused;
            }

            if (asked.Refused != null)
            {
                answering = AnswersLongEnough();
            }
            else if (!answering.HasTimeLeft)
            {
                return null;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }

        return null;
    }

    private static LiveWaitBudget AnswersLongEnough() => LiveWaitBudget.Of(DifferenceWatch.AnnouncementTime + TimeSpan.FromSeconds(20));

    /// <summary>Stops here unless every mail a repair or a refusal is about is one of this run's: no other mail is ever moved, or named in the output.</summary>
    private void RequireOwn(IReadOnlyList<MissingMailView>? mails, int? inAll)
    {
        Assert.NotNull(mails);
        Assert.NotEmpty(mails);
        Assert.True(mails.Count == inAll, inAll + " mails are missing and " + mails.Count + " are named, so not each of them is known to be this run's" + NothingShown);
        Assert.True(
            mails.All(m => Q149ProbeGuards.RefuseSubject(m.Subject, _fixture.RunMarker) == null),
            "a mail is missing that is not this run's, and no repair is run over it" + NothingShown);
    }

    /// <summary>
    /// Each mail that was moved to "Not searchable" is a hit there once Windows Search has read it at its new place, and until then the
    /// answer says how many the index lacks there.
    /// </summary>
    private void RequireFoundOrNamed(SearchOutcome answer, IReadOnlyList<SearchFixMovedMail> moved)
    {
        List<string?> found = MailsIn(answer).Where(StandsApart).Select(h => h.Subject).ToList();
        Say(found.Count + " of " + moved.Count + " moved mail(s) read at the new place, and hits there");
        Assert.All(found, subject => Assert.Contains(moved, m => m.Subject == subject));
        Assert.DoesNotContain(answer.Hits, h => !StandsApart(h) && moved.Any(m => m.Subject == h.Subject));
        List<string> said = (answer.Advice ?? Array.Empty<string>()).Where(a => a.Contains(NotSearchableFolder.Name, StringComparison.Ordinal)).ToList();
        Assert.Equal(
            found.Count == moved.Count ? Array.Empty<string>() : new[] { SearchRefusalTexts.StandingApart(Hub, moved.Count - found.Count) },
            said);
    }

    /// <summary>The hits that are mails: the text of an attachment is a hit of its own.</summary>
    private static List<HitSummary> MailsIn(SearchOutcome answer) => answer.Hits.Where(h => h.AttachmentFileName == null).ToList();

    /// <summary>Whether a hit stands in the folder the repair moves mails to.</summary>
    private static bool StandsApart(HitSummary hit) => string.Equals(hit.Folder, NotSearchableFolder.Name, StringComparison.OrdinalIgnoreCase);

    private SearchOutcome Healthy(MailService service, SearchRequest question)
    {
        AskedSearch asked = AskUntil(service, question, a => a.Answer != null, CatchesUpWithin);
        Assert.True(asked.Answer != null, "a search that should answer here does not: " + asked.Describe());
        return asked.Answer!;
    }

    private AskedSearch AskUntil(MailService service, SearchRequest question, Predicate<AskedSearch> enough, TimeSpan atMost) =>
        AskedSearch.Until(service, question, enough, atMost, said => Say(said + " [" + StateOfWindowsSearch() + "]"));

    /// <summary>What Windows Search is at, without starting its service.</summary>
    private static string StateOfWindowsSearch()
    {
        string service = CatalogAsks.Read(askCatalog: false).Service;
        if (service != "running")
        {
            return service;
        }

        CatalogReading now = CatalogAsks.Read();
        return now.Status + " " + now.Queue;
    }

    /// <summary>
    /// Waits until Windows Search is done. After a start of its service it goes through everything for minutes (160 seconds were measured) and is asked
    /// for no mail meanwhile, and the test before this one started it. With <paramref name="forAWhile"/> it has to say so for that long.
    /// </summary>
    private void AtRest(TimeSpan forAWhile = default)
    {
        const string Done = "IDLE 0/0/0";
        LiveWaitBudget budget = LiveWaitBudget.Of(CatchesUpWithin);
        var rested = new Stopwatch();
        string now;
        while (((now = StateOfWindowsSearch()) != Done || rested.Elapsed < forAWhile) && budget.HasTimeLeft)
        {
            if (now != Done)
            {
                rested.Reset();
            }
            else
            {
                rested.Start();
            }

            Thread.Sleep(TimeSpan.FromSeconds(3));
        }

        Say("Windows Search at rest: " + now);
        Assert.True(now == Done, "Windows Search did not come to rest in " + CatchesUpWithin.TotalMinutes + " minutes" + NothingShown);
    }

    private AskedSearch Ask(MailService service, SearchRequest question) => AskUntil(service, question, _ => true, TimeSpan.Zero);

    private SearchFixOutcome Fix(MailService service, SearchFixRequest request)
    {
        SearchFixOutcome outcome = service.FixSearch(request);
        Say(request.Fix + ": " + outcome.Status + ". " + LiveSearches.WithoutOthersSubjects(outcome.Message, outcome.Moved?.Select(m => m.Subject)));
        return outcome;
    }

    /// <summary>The first call, which is held back: what it would do, over these <paramref name="mails"/>.</summary>
    private string HeldBack(MailService service, SearchFixRequest request, IEnumerable<MissingMailView>? mails = null)
    {
        string would = RepairAsks.HeldBack(service, request);
        Say(request.Fix + ", held back: " + LiveSearches.WithoutOthersSubjects(would, mails?.Select(m => m.Subject)));
        return would;
    }

    /// <summary>What a refusal offers, as the tool takes it.</summary>
    private static SearchFixRequest RequestOf(SearchFixOffer? offer, string fix)
    {
        Assert.NotNull(offer);
        Assert.Equal(fix, offer.Arguments["fix"]);
        return new SearchFixRequest
        {
            Fix = fix,
            StoreId = offer.Arguments.TryGetValue("store_id", out object? store) ? (string)store : null,
            FolderId = offer.Arguments.TryGetValue("folder_id", out object? folder) ? (string)folder : null,
            OtherFixRefused = offer.Arguments.ContainsKey("other_fix_refused"),
        };
    }

    private static NotedSearchService Noted(MailService service)
    {
        NotedSearchService windows = new();
        service.SearchFixes = new ISearchFix[] { new RestartWindowsSearch(service, windows) };
        return windows;
    }

    private void StopTheService()
    {
        Say(SearchGuest.Do("stop"));
        string now = CatalogAsks.Read(askCatalog: false).Service;
        Assert.True(now == "stopped", "Windows Search was stopped and is " + now + " again" + NothingShown);
    }

    /// <summary>What the service manager says once the service is past "starting", or after half a minute. Its program runs from the first moment of a start.</summary>
    private static string OnceStarted()
    {
        LiveWaitBudget budget = LiveWaitBudget.OfSeconds(30);
        string now;
        while ((now = CatalogAsks.Read(askCatalog: false).Service) == "starting" && budget.HasTimeLeft)
        {
            Thread.Sleep(250);
        }

        return now;
    }

    private SearchRequest InTheHub(MailService service, string words) => new() { Query = words, StoreId = LiveIds.StoreId(service, Hub), Top = 50 };

    /// <summary>
    /// Hands mails to the guest's own sink, from where Outlook fetches them. The last word of each subject is its label. By its place among them a mail
    /// can have been sent earlier, and have an attachment of so many times forty thousand letters.
    /// </summary>
    private void Submit(string label, int count, Func<int, DateTime?>? sentUtc = null, Func<int, int>? words = null)
    {
        Assert.NotNull(_fixture.Settings.MailSink);
        SinkInjector.Submit(
            _fixture.Settings.MailSink,
            Hub,
            _fixture.RunMarker,
            Enumerable.Range(0, count).Select(i =>
            {
                string name = label + (i + 1).ToString(CultureInfo.InvariantCulture);
                return new WireMail(name, LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, name))
                {
                    Text = "An ordinary mail of a test.",
                    SentUtc = sentUtc?.Invoke(i),
                    Attachments = new[] { (name + ".txt", string.Concat(Enumerable.Repeat("a few ordinary words ", 2_000 * (words?.Invoke(i) ?? 1)))) },
                };
            }).ToList());
        LiveOutlookTestMailer.RequestDelivery();
        Say(count + " mails of this run on their way: " + label);
    }

    /// <summary>The ids of the mails with this label, once Outlook has them all in the Inbox.</summary>
    private List<string> Arrived(string label, int count)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
        while (true)
        {
            List<string> ids = OutlookAsks.Marked(Hub, 6, _fixture.RunMarker)
                .Where(m => m.Label.StartsWith(label, StringComparison.Ordinal)).OrderBy(m => m.Label, StringComparer.Ordinal).Select(m => m.Id).ToList();
            if (ids.Count == count)
            {
                return ids;
            }

            Assert.True(budget.HasTimeLeft, ids.Count + " of " + count + " mails came into the hub's Inbox in 3 minutes" + NothingShown);
            LiveOutlookTestMailer.RequestDelivery();
            Thread.Sleep(TimeSpan.FromSeconds(5));
        }
    }

    /// <summary>The address the index holds a mail of the run under, once there is only the one of where it stands now.</summary>
    private string AddressOf(string scope, string label)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(2));
        while (true)
        {
            IReadOnlyList<string> urls = EntriesOf(scope, label);
            if (urls.Count == 1)
            {
                return urls[0];
            }

            Assert.True(budget.HasTimeLeft, "the index holds " + urls.Count + " entries of one mail" + NothingShown);
            Thread.Sleep(TimeSpan.FromSeconds(3));
        }
    }

    /// <summary>
    /// The addresses the index holds a mail of the run under, or every mail whose label begins like <paramref name="label"/> where that ends in a star.
    /// While Windows Search reads mails again it can break a question off after its whole minute (seen once), so it is asked up to three times.
    /// </summary>
    private IReadOnlyList<string> EntriesOf(string scope, string label)
    {
        for (int asked = 1; ; asked++)
        {
            var clock = Stopwatch.StartNew();
            try
            {
                return IndexAsks.Urls(
                    scope,
                    "CONTAINS(System.Subject, '\"" + _fixture.RunMarker + "\"') AND CONTAINS(System.Subject, '\"" + label + "\"') AND System.Message.MessageClass IS NOT NULL");
            }
            catch (OleDbException ex) when (asked < 3)
            {
                Say(
                    "the index broke off a question of the test's own after " + clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture) + " s: 0x"
                    + ex.ErrorCode.ToString("X8", CultureInfo.InvariantCulture) + " [" + StateOfWindowsSearch() + "]");
            }
        }
    }

    /// <summary>move_mail, of this run's own mails within the hub; the ids they have then.</summary>
    private List<string> Move(MailService service, IEnumerable<string> ids, string folderId)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Move, "move_mail");
        MoveMailOutcome moved = service.MoveMail(ids.ToList(), folderId);
        Assert.All(moved.Items, i => Assert.True(i.Ok, i.Error));
        return moved.Items.Select(i => i.NewEntryId!).ToList();
    }

    /// <summary>The folder a mail stands in, as Outlook says it.</summary>
    private string? ParentOf(string entryId)
    {
        (bool opens, string? parent, string? error) = LiveOutlookTestMailer.ReadItemParent(Hub, entryId);
        Assert.True(opens, "the mail does not open where the repair said it is: " + error);
        return parent;
    }

    private void Say(string line) => _output.WriteLine((_clock.ElapsedMilliseconds / 1000.0).ToString("000.0", CultureInfo.InvariantCulture) + " " + line);
}

/// <summary>The one that only stops the service first, and last the ones that throw the index away.</summary>
public sealed class SearchRepairOrder : ITestCaseOrderer
{
    public IEnumerable<TTestCase> OrderTestCases<TTestCase>(IEnumerable<TTestCase> testCases)
        where TTestCase : ITestCase
    {
        return testCases.OrderBy(c => c.TestMethod.Method.Name, StringComparer.Ordinal);
    }
}
