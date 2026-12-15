using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A paged exhaustive scan that resumes after Outlook restarts returns no mail twice and misses none - on a cached
/// Exchange mailbox, where it did return mail twice until 2026-11-18 (stream E2's finding).
/// <para>
/// <b>What was wrong.</b> Each page of an exhaustive scan remembers the mail the pages before it returned - its
/// already-returned set, the items tied at its date cursor and its row position - so that none comes back. It
/// remembered them by the EntryID the folder's table gives, and on a cached Exchange store that is a SHORT-TERM id,
/// good only in the Outlook session that handed it out. After a restart the next page could not recognise anything
/// an earlier page had returned. The scan keys that state on each row's long-term EntryID now
/// (<c>OutlookComSession.ScanRowKey</c>, read from <c>PR_LONGTERM_ENTRYID_FROM_TABLE</c>). <c>T1/ResumableScanTests</c>
/// pins which id is the key; only Outlook can say that the key survives a restart - that the id a page records is the
/// one the next session's table gives again, and that the folders the walk finished are still known by their ids.
/// </para>
/// <para>
/// <b>It writes, in the test account alone, and takes everything back.</b> The test account holds too little mail to
/// page through (runbook section 4.4a: "a resume token from an exhaustive scan of the empty hub"), so the test sends
/// the hub <see cref="Seeds"/> mails of its own, each carrying the tag, the run's marker and a word nothing else in
/// the mailbox has. The scan is scoped to the hub's store and to that word, so it reads nothing but those mails and
/// their Sent Items copies, and the tested sweep deletes every copy before the test ends, in the folders the Exchange
/// VM's sweep covers. The bystander mailbox is never scanned and never written: the mail goes to the hub's own address
/// only (<c>LiveRecipientGuard</c>), and the scan's store is the hub's. The test then ends with the suite's own sweep
/// (<see cref="LiveArtifactSweep.ProveNoTaggedArtifactRemains"/>), the last proof of the run: in the bystander mailbox
/// that sweep only counts tagged items, as the start of every run on the Exchange VM does, and deletes nothing.
/// </para>
/// <para>
/// <b>Outlook is restarted the shared way</b> (<see cref="LiveOutlookRestart"/>, AGENTS.md mailbox-safety rule 7):
/// the S7 counts first, a user's close of its window, never a kill - and started again with its window, as the guest
/// runner starts it. That is why the test sits in the Lifecycle collection, which runs last because it bounces Outlook.
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveScanAcrossRestartTests
{
    /// <summary>Mails seeded. With their Sent Items copies they fill more pages of <see cref="SmallPage"/> than there are restarts.</summary>
    internal const int Seeds = 5;

    /// <summary>Two, as in <see cref="LiveResumableScanTests"/>: a one-item page cannot show an ordering fault within a page.</summary>
    internal const int SmallPage = 2;

    /// <summary>
    /// The pages after which Outlook is restarted, while the chain goes on: the first, so the next page resumes inside a
    /// folder on its date cursor and the items tied at it, and the third, which with the Sent Items copies lies past the
    /// folder the walk finished first.
    /// </summary>
    internal static readonly IReadOnlyList<int> RestartAfterPages = new[] { 1, 3 };

    /// <summary>What the restarts name as what did not run when they have to stop.</summary>
    internal const string Scenario = "the paged scan across an Outlook restart";

    /// <summary>
    /// How long a restart waits for Outlook's window. Generous: a slow start is not what this test is about, and the
    /// guests' Outlook took up to 585 s to show its window while the host was saturated (runbook section 4.5).
    /// </summary>
    private static readonly TimeSpan WindowBudget = TimeSpan.FromMinutes(10);

    /// <summary>
    /// A stop on paging, so a chain that does not end fails the test rather than the run. The chain needs five or six
    /// pages (ten mails, two a page); a loop shows long before this.
    /// </summary>
    private const int MaxPages = 24;

    /// <summary>How far before the first send the scan's date bound lies: the server's clock files the mail.</summary>
    private static readonly TimeSpan BoundLead = TimeSpan.FromMinutes(10);

    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveScanAcrossRestartTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void APagedScanResumedAfterOutlookRestarts_ReturnsNoMailTwice_AndMissesNone()
    {
        MailService service = _fixture.Service;
        string hub = _fixture.Hub;

        // Outlook with its window, as the runner starts it: a window-less Outlook may leave a self-sent mail in the
        // Outbox (soak fix 15), and the first restart then has a window to close like a user.
        Assert.True(
            LiveOutlookRestart.EnsureWindowed(_fixture.Settings, Scenario, _output.WriteLine, WindowBudget),
            "the start stood aside for a person at the keyboard - nothing was proved");
        string hubStoreId = LiveIds.StoreId(service, hub);
        RequireACachedExchangeHub(hub);

        // A word no other item in the mailbox has: the scan's question, so it reads this test's mail and nothing else.
        string word = "scanrestart" + Guid.NewGuid().ToString("N").Substring(0, 12);
        DateTime boundUtc = DateTime.UtcNow - BoundLead;
        int restarts = 0;
        try
        {
            SeedAndWait(hub, word);

            // The ground truth: the whole scope in one page, twice over until two answers agree - a copy the
            // server files late must not count as one the paged scan invented.
            Dictionary<string, string> expected = StableGroundTruth(service, hubStoreId, word, boundUtc, hub);
            Assert.True(
                expected.Count >= Seeds,
                $"the unpaged scan found {expected.Count} of the {Seeds} mails this test sent - it cannot be the ground truth");

            // The control: the same scan paged with no restart, so that a page that comes back twice can be told
            // from one that comes back twice only because Outlook restarted.
            PagedScan control = PageThrough(service, hubStoreId, word, boundUtc, hub, "control", restartAfter: Array.Empty<int>());
            Assert.True(
                control.Pages < MaxPages,
                $"the chain did not end within {MaxPages} pages WITHOUT any restart - the scan loops on this mail by itself (see the page lines)");
            Assert.True(
                control.Duplicates.Count == 0,
                $"{control.Duplicates.Count} mail(s) came back on a later page WITHOUT any restart: "
                + string.Join(",", control.Duplicates.Take(5).Select(Prefix)));
            AssertSetsEqual(expected.Keys, control.Seen);

            // The same scan, paged, with Outlook restarted between pages.
            PagedScan restarted = PageThrough(service, hubStoreId, word, boundUtc, hub, "restart", RestartAfterPages);
            restarts = restarted.Restarts;
            Assert.True(restarted.Pages < MaxPages, $"the chain did not end within {MaxPages} pages across the restarts (see the page lines)");

            // Without a page that resumed after a restart, nothing here was about a restart at all.
            Assert.True(
                restarted.ResumedAfterRestart > 0,
                $"no page resumed the chain after an Outlook restart ({restarted.Pages} page(s), {restarted.Restarts} restart(s)) - "
                + $"the scan needs more than {SmallPage} mails to page through");

            // THE ACCEPTANCE: nothing twice, nothing missed.
            Assert.True(
                restarted.Duplicates.Count == 0,
                $"{restarted.Duplicates.Count} mail(s) came back on a later page after an Outlook restart: "
                + string.Join(",", restarted.Duplicates.Take(5).Select(Prefix)));
            AssertSetsEqual(expected.Keys, restarted.Seen);
        }
        finally
        {
            // S3: this test's own mail - the tag and this collection's marker - in the folders the Exchange VM's
            // sweep covers, Junk Email among them; Deleted Items last, so the deletes are purged too.
            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                hub, _fixture.RunMarker, folderIds: LiveArtifactSweep.FoldersFor(_fixture.Settings));
            _output.WriteLine($"cleanup: {deleted} tagged item(s) of this test deleted (stable zero), after {restarts} restart(s)");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(hub, _fixture.RunMarker, LiveArtifactSweep.FoldersFor(_fixture.Settings)));

        // S3, the run's proof: this test writes in the Lifecycle collection, which runs after the sweeps of
        // LiveDraftTests and LiveSendTests, so it ends with the same sweep. It proves, after this test's writes, that the
        // run left no tagged item in any store - which is what closes the Exchange VM's run ledger clean when this test
        // runs alone. A store no test may write to may keep the tagged items it held before the run.
        LiveArtifactSweep.ProveNoTaggedArtifactRemains(_fixture.Settings, _output.WriteLine);
    }

    /// <summary>What one paged pass found: the mail it saw, the repeats, its pages and its restarts.</summary>
    private sealed record PagedScan(HashSet<string> Seen, List<string> Duplicates, int Pages, int Restarts, int ResumedAfterRestart);

    /// <summary>
    /// Pages the scan through, <see cref="SmallPage"/> at a time, restarting Outlook after each page
    /// <paramref name="restartAfter"/> names while the chain goes on. Every page is logged with its resume cursor and
    /// each hit's seed number, folder and received time - this test's own mail, never a subject - and a repeat is
    /// marked, so that a chain that loops shows where and on what.
    /// </summary>
    private PagedScan PageThrough(
        MailService service, string hubStoreId, string word, DateTime boundUtc, string hub, string pass, IReadOnlyList<int> restartAfter)
    {
        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        List<string> duplicates = new();
        string? token = null;
        int pages = 0;
        int restarts = 0;
        int resumedAfterRestart = 0;
        bool restartedSinceLastPage = false;
        Stopwatch clock = Stopwatch.StartNew();
        while (pages < MaxPages)
        {
            SearchRequest request = NewRequest(hubStoreId, word, boundUtc, SmallPage);
            request.ResumeToken = token;
            SearchOutcome page = service.Search(request);
            pages++;
            Assert.NotNull(page.Exhaustive);
            ExhaustiveInfo info = page.Exhaustive!;

            List<string> hits = new();
            foreach (HitSummary hit in page.Hits)
            {
                string entryId = EntryIdOf(service, hit, hub);
                bool repeat = !seen.Add(entryId);
                if (repeat)
                {
                    duplicates.Add(entryId);
                }

                hits.Add((repeat ? "*" : string.Empty) + "#" + SeedNumber(hit.Subject, word) + "/" + (hit.FolderKind ?? "-") + "@"
                    + (hit.ReceivedUtc?.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture) ?? "-"));
            }

            _output.WriteLine(
                $"{pass} page {pages}: [{string.Join(" ", hits)}] cursor={info.Position?.ResumeCursorUtc?.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture) ?? "-"} "
                + $"tier={info.Position?.ResumeTier ?? "-"} resumed={info.Resumed?.ToString() ?? "-"} positionLost={info.ResumePositionLost?.ToString() ?? "-"} "
                + $"unsorted={info.ResumedUnsorted?.ToString() ?? "-"} cursorFolderMissing={info.CursorFolderMissing?.ToString() ?? "-"} "
                + $"treeChanged={info.TreeChangedFolders?.ToString(CultureInfo.InvariantCulture) ?? "-"} "
                + $"folders={info.Position?.FoldersDone.ToString(CultureInfo.InvariantCulture) ?? "-"}/{info.Position?.FoldersTotal.ToString(CultureInfo.InvariantCulture) ?? "-"} "
                + $"stopReason={info.StopReason} afterRestart={restartedSinceLastPage}");

            if (restartedSinceLastPage)
            {
                // The page after a restart continued the chain, in the folder it had stopped in: a cursor folder
                // that could not be found again would mean the folders' ids did not survive the restart either.
                Assert.True(info.Resumed == true, $"{pass} page {pages} came after an Outlook restart and did not resume the chain");
                Assert.True(
                    info.CursorFolderMissing != true,
                    $"{pass} page {pages} could not find the folder the chain stopped in after Outlook restarted");
                resumedAfterRestart++;
                restartedSinceLastPage = false;
            }

            if (info.NextToken == null)
            {
                Assert.Equal("complete", info.StopReason);
                break;
            }

            token = info.NextToken;
            if (restartAfter.Contains(pages))
            {
                OutlookRestart? restart = LiveOutlookRestart.Restart(_fixture.Settings, Scenario, _output.WriteLine, WindowBudget);
                Assert.True(restart != null, "the restart stood aside for a person at the keyboard - nothing was proved");
                Assert.True(restart!.IsNewOutlook, "the restart did not leave a new Outlook: " + restart.Describe());
                restarts++;
                restartedSinceLastPage = true;
            }
        }

        _output.WriteLine(
            $"{pass}: pages={pages} top={SmallPage} unique={seen.Count} duplicates={duplicates.Count} restarts={restarts} "
            + $"resumedAfterRestart={resumedAfterRestart} totalMs={clock.ElapsedMilliseconds}");
        return new PagedScan(seen, duplicates, pages, restarts, resumedAfterRestart);
    }

    /// <summary>The seed number this test put after its word in a subject of its own, or "?" for any other.</summary>
    private static string SeedNumber(string? subject, string word)
    {
        int at = subject?.IndexOf(word + " ", StringComparison.Ordinal) ?? -1;
        if (at < 0)
        {
            return "?";
        }

        string rest = subject!.Substring(at + word.Length + 1).Trim();
        return rest.Length > 0 && rest.All(char.IsDigit) ? rest : "?";
    }

    /// <summary>Sends the hub <see cref="Seeds"/> tagged mails and waits until each is in its Inbox.</summary>
    private void SeedAndWait(string hub, string word)
    {
        List<(string Subject, DateTime SentUtc)> sent = new();
        for (int i = 1; i <= Seeds; i++)
        {
            string label = word + " " + i.ToString(CultureInfo.InvariantCulture);
            string subject = LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, label);
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(
                hub, subject, "Mail " + i.ToString(CultureInfo.InvariantCulture) + " of " + Seeds.ToString(CultureInfo.InvariantCulture)
                    + " for the paged scan across an Outlook restart: " + word + ".",
                attachmentPath: null);
            sent.Add((subject, sentUtc));
        }

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
        foreach ((string subject, DateTime sentUtc) in sent)
        {
            _ = LiveInboxArrival.WaitFor(session, hub, subject, sentUtc);
        }

        _output.WriteLine($"seeded: {Seeds} mail(s) sent to the hub and arrived in its Inbox");
    }

    /// <summary>
    /// One unpaged scan's mail, by long-term EntryID - taken again until two answers five seconds apart agree, at most
    /// four times, so the ground truth does not move under the paged scan.
    /// </summary>
    private Dictionary<string, string> StableGroundTruth(MailService service, string hubStoreId, string word, DateTime boundUtc, string hub)
    {
        Dictionary<string, string>? previous = null;
        for (int attempt = 1; attempt <= 4; attempt++)
        {
            SearchOutcome whole = service.Search(NewRequest(hubStoreId, word, boundUtc, top: 100));
            Assert.NotNull(whole.Exhaustive);
            Assert.Equal("complete", whole.Exhaustive!.StopReason);
            Assert.Null(whole.Exhaustive.NextToken);
            Dictionary<string, string> found = EntryIdsOf(service, whole, hub);
            _output.WriteLine($"ground truth {attempt}: {found.Count} mail(s), engine={whole.Exhaustive.Engine}");
            if (previous != null && previous.Count == found.Count && previous.Keys.All(found.ContainsKey))
            {
                return found;
            }

            previous = found;
            Thread.Sleep(5000);
        }

        Assert.Fail("the unpaged scan did not give the same answer twice in a row - the mailbox kept changing under it");
        return previous!;
    }

    private static SearchRequest NewRequest(string hubStoreId, string word, DateTime boundUtc, int top)
    {
        return new SearchRequest
        {
            Exhaustive = true,
            StoreId = hubStoreId,

            // The word as a prefix stem: matched with LIKE in either engine, so the answer does not wait on the
            // index having taken the new mail in.
            Query = word + "*",
            AfterUtc = boundUtc,
            Top = top,
            SnippetChars = 0,
        };
    }

    /// <summary>
    /// The long-term EntryIDs behind one answer's hits, each read back through <c>read</c>, with the folder each was
    /// found in. Every hit must be this test's own mail, in the hub: the scan reads nothing else.
    /// </summary>
    private static Dictionary<string, string> EntryIdsOf(MailService service, SearchOutcome outcome, string hub)
    {
        Dictionary<string, string> ids = new(StringComparer.OrdinalIgnoreCase);
        foreach (HitSummary hit in outcome.Hits)
        {
            ids[EntryIdOf(service, hit, hub)] = hit.FolderKind ?? "-";
        }

        return ids;
    }

    /// <summary>One hit's long-term EntryID, read back through <c>read</c>; the hit must be this test's own mail, in the hub.</summary>
    private static string EntryIdOf(MailService service, HitSummary hit, string hub)
    {
        Assert.True(
            string.Equals(hit.Store, hub, StringComparison.OrdinalIgnoreCase),
            "the scan returned mail from a store other than the hub's own entry");
        Assert.True(
            LiveOutlookTestMailer.CarriesSubjectTag(hit.Subject),
            "the scan returned mail that is not this test's - its question should match nothing else");
        return service.Read(hit.Id, maxBodyChars: 0).EntryId;
    }

    /// <summary>Refuses unless the hub is a cached Exchange store - the one store whose table ids are short-term.</summary>
    private static void RequireACachedExchangeHub(string hub)
    {
        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: false, onOutlookGone: null, lifetimePin: false);
        ComStoreDetail? detail = session.GetStoreDetails().FirstOrDefault(
            d => string.Equals(d.DisplayName, hub, StringComparison.OrdinalIgnoreCase));
        Assert.True(detail != null, "the hub is not a store of the running profile");
        Assert.True(
            ShortDecodedIdExpectation.FormatOf(detail!.ExchangeStoreType, detail.IsCachedExchange) == DecodedIdStoreFormat.CachedExchange,
            "the hub is not a cached Exchange store (Requires=CachedExchange)");
    }

    private static void AssertSetsEqual(IEnumerable<string> expected, HashSet<string> actual)
    {
        HashSet<string> wanted = new(expected, StringComparer.OrdinalIgnoreCase);
        List<string> missing = wanted.Where(id => !actual.Contains(id)).ToList();
        List<string> extra = actual.Where(id => !wanted.Contains(id)).ToList();
        if (missing.Count == 0 && extra.Count == 0)
        {
            return;
        }

        // Counts and id PREFIXES only - never a subject or a body (S4).
        Assert.Fail(
            $"the paged scan across the restarts and the unpaged scan disagree: {missing.Count} mail(s) only the unpaged scan "
            + $"found ({string.Join(",", missing.Take(5).Select(Prefix))}), {extra.Count} only the paged one found "
            + $"({string.Join(",", extra.Take(5).Select(Prefix))})");
    }

    private static string Prefix(string entryId)
    {
        return entryId.Length <= 8 ? entryId : entryId.Substring(0, 8);
    }
}
