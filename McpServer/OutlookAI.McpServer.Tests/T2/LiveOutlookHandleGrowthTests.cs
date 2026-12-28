using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// WHAT MAKES OUTLOOK.EXE'S HANDLES GROW (Q256 (a), decided 2026-12-21; runbook section 4.18). The hunt of 2026-12-16 saw
/// 12 to 17 more handles in OUTLOOK.EXE with every drafting call and no plateau, but not which object, which call, or
/// whether OutlookAI keeps them. These tests read Outlook's handle table by type from outside
/// (<see cref="ProcessHandleCensus"/>) before and after a number of calls of ONE kind, so what a kind of call leaves
/// behind is a difference of two readings over a count:
/// <list type="bullet">
/// <item>every plain Outlook call alone, made by test code that releases each reference at once - any program's calls;</item>
/// <item>every tool of the real server alone, over stdio, and then the server ended: what drops with it was held by
/// references of its COM host, what stays is Outlook's own; and once more after minutes with nobody calling.</item>
/// </list>
/// Each test starts an Outlook of its own, through the one graceful stop and start the live tests share, and runs only in
/// a run that selects the compose collection alone (<see cref="Q149RunGate"/>). Every item written is the hub's, carries
/// the tag and this run's marker, and is in the run's ledger; nothing is deleted but by the steps that measure a delete.
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveOutlookHandleGrowthTests
{
    /// <summary>olFolderSentMail.</summary>
    private const int SentItems = 5;

    /// <summary>How long Outlook gets to let go of what a kind of call released, before it is read.</summary>
    private static readonly TimeSpan Settle = TimeSpan.FromSeconds(2);

    /// <summary>How long one step's calls may take in all.</summary>
    private static readonly TimeSpan StepBudget = TimeSpan.FromMinutes(10);

    /// <summary>How long a draft's window stands before it is closed again: the add-in's pane comes in as it is activated.</summary>
    private static readonly TimeSpan ShownFor = TimeSpan.FromSeconds(2);

    /// <summary>How long Outlook is left alone before the last reading.</summary>
    private static readonly TimeSpan IdleWait = TimeSpan.FromMinutes(4);

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private int _step;
    private int _windowsWithThePane;

    public LiveOutlookHandleGrowthTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private Q149Run Run => _fixture.Run;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void EachPlainOutlookCall_Alone()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "plain";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-source", out _);
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        int pid = OnlyOutlook();
        ProcessHandleReading legStart;
        using (Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false))
        {
            Begins(Leg, client);
            string store = Q149Drafts.HubStoreId(Run, client);
            List<string> made = new();

            // Once each, unmeasured: what Outlook loads the first time - Word, the form page, the add-in's part - is not growth.
            made.Add(SaveDerived(client, source, store, forward: false, 0));
            OnDraft(client, made[0], store, DraftStep.EditAndSave, 0);
            legStart = Settled(pid);

            Step(Leg, "nothing", 1, _ => Thread.Sleep(5_000));
            Step(Leg, "attach a client and release it", 10, _ => Q149OutlookClient.Connect(new Stopwatch(), allowStart: false).Dispose());
            Plain(client, Leg, "open a mail", 30, (app, ns, i) => WithItem(ns, source, store, item => { }));
            Plain(client, Leg, "open a mail, read its subject", 30, (app, ns, i) => WithItem(ns, source, store, item => _ = (string?)((dynamic)item).Subject));
            Plain(client, Leg, "open a mail, read its body", 30, (app, ns, i) => WithItem(ns, source, store, item => _ = (string?)((dynamic)item).Body));
            Plain(client, Leg, "open a mail, read its HTML", 30, (app, ns, i) => WithItem(ns, source, store, item => _ = (string?)((dynamic)item).HTMLBody));
            Plain(client, Leg, "open a mail, close it discarding", 30, (app, ns, i) => WithItem(ns, source, store, item => ((dynamic)item).Close(LiveComposeProbe.OlDiscard)));
            Plain(client, Leg, "open a mail, take its parent folder", 30, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Parent)));
            Plain(client, Leg, "open a mail, read a property by its accessor", 30, (app, ns, i) => WithItem(ns, source, store, item =>
            {
                object accessor = ((dynamic)item).PropertyAccessor;
                try
                {
                    _ = (object?)((dynamic)accessor).GetProperty("http://schemas.microsoft.com/mapi/proptag/0x0037001F");
                }
                finally
                {
                    Q149Com.Release(accessor);
                }
            }));
            Plain(client, Leg, "open a mail, read its recipients", 30, (app, ns, i) => WithItem(ns, source, store, item => _ = Q149Drafts.ReadRecipients((dynamic)item)));
            Plain(client, Leg, "open a mail, walk its conversation", 20, (app, ns, i) => WithItem(ns, source, store, item => WalkConversation(item)));
            Plain(client, Leg, "read the Inbox by a table", 20, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => ReadTable(folder)));
            Plain(client, Leg, "read the first ten of the Inbox as items", 10, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => ReadItems(folder, 10)));
            Plain(client, Leg, "walk the stores and their top folders", 10, (app, ns, i) => WalkStores(ns));

            Plain(client, Leg, "reply, released unsaved", 20, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Reply())));
            Plain(client, Leg, "forward, released unsaved", 20, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Forward())));
            Plain(client, Leg, "new mail, released unsaved", 20, (app, ns, i) => Q149Com.Release((object?)((dynamic)app).CreateItem(0)));

            List<string> replies = new();
            Step(Leg, "reply, saved and released", 20, i => replies.Add(SaveDerived(client, source, store, forward: false, i)));
            Step(Leg, "forward, saved and released", 20, i => made.Add(SaveDerived(client, source, store, forward: true, i)));
            Step(Leg, "new mail, saved and released", 20, i => made.Add(Q149Drafts.CreateTaggedDraft(Run, client, "handles-new-" + i.ToString(CultureInfo.InvariantCulture), null, addressToHub: true).EntryId));
            made.AddRange(replies);

            foreach (DraftStep step in Enum.GetValues<DraftStep>())
            {
                Step(Leg, "a saved reply: " + Describe(step), 20, i => OnDraft(client, replies[i % replies.Count], store, step, i));
            }

            Step(Leg, "a saved reply: its HTML rewritten and saved, no inspector", 20, i => Rewrite(client, replies[i % replies.Count], store, i));
            Step(Leg, "new mail with an HTML body, saved and released", 20, i => made.Add(Q149Drafts.CreateTaggedDraft(Run, client, "handles-html-" + i.ToString(CultureInfo.InvariantCulture), "<html><body><p>New " + i.ToString(CultureInfo.InvariantCulture) + "</p></body></html>", addressToHub: true).EntryId));
            Step(Leg, "delete a draft by the tested helper", 20, i => _ = LiveOutlookTestMailer.DeleteItemByEntryId(Run.Hub, made[i], Run.Marker));

            // Last: whether closing a reply nobody saved gives back what Reply() left behind. It could go either way, so
            // nothing comes after it but the waits.
            Plain(client, Leg, "reply, closed discarding, released unsaved", 20, (app, ns, i) => WithItem(ns, source, store, item =>
            {
                object reply = ((dynamic)item).Reply();
                try
                {
                    ((dynamic)reply).Close(LiveComposeProbe.OlDiscard);
                }
                finally
                {
                    Q149Com.Release(reply);
                }
            }));
            Step(Leg, "nothing, a minute", 1, _ => Thread.Sleep(60_000));
        }

        Reading(Leg, "after the plain client let go, against the leg's start", legStart, pid);
    }

    /// <summary>
    /// Whether Outlook gets back the window objects a draft's window takes, of which Windows allows a program 10,000 USER
    /// and 10,000 GDI: 200 drafts shown for two seconds and closed, the counts after every twenty of them, and after one,
    /// five and ten minutes with nobody calling. With -WithAddIn every window has the tested add-in's pane; with
    /// -WithoutAddIn it is what Outlook itself leaves.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void TwoHundredDraftsShownAndClosed()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "shown";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-shown", out _);
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        int pid = OnlyOutlook();
        using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        Begins(Leg, client);
        string store = Q149Drafts.HubStoreId(Run, client);
        List<string> replies = Enumerable.Range(0, 20).Select(i => SaveDerived(client, source, store, forward: false, i)).ToList();

        // Once, unmeasured, as in the plain leg: what Outlook and the add-in load the first time.
        OnDraft(client, replies[0], store, DraftStep.Show, 0);
        ProcessHandleReading first = Settled(pid);
        IReadOnlyDictionary<string, int> windows = ProcessHandleCensus.WindowsByClass(pid);
        _windowsWithThePane = 0;
        for (int part = 1; part <= 10; part++)
        {
            Step(Leg, "a saved reply: " + Describe(DraftStep.Show) + ", part " + part.ToString(CultureInfo.InvariantCulture), replies.Count,
                i => OnDraft(client, replies[i], store, DraftStep.Show, i));
        }

        Run.Log("handles, " + Leg + ": the add-in's pane stood in " + _windowsWithThePane.ToString(CultureInfo.InvariantCulture) + " of the 200 windows");
        Reading(Leg, "after the 200", first, pid);
        WindowsLeft(Leg, "after the 200", windows, pid);
        foreach ((int wait, int idle) in new[] { (1, 1), (4, 5), (5, 10) })
        {
            Thread.Sleep(TimeSpan.FromMinutes(wait));
            Reading(Leg, "after " + idle.ToString(CultureInfo.InvariantCulture) + " idle minute(s)", first, pid);
        }

        WindowsLeft(Leg, "after 10 idle minutes", windows, pid);
    }

    /// <summary>Which windows Outlook has more or fewer of than <paramref name="before"/>, by class.</summary>
    private void WindowsLeft(string leg, string name, IReadOnlyDictionary<string, int> before, int pid)
    {
        IReadOnlyDictionary<string, int> now = ProcessHandleCensus.WindowsByClass(pid);
        IEnumerable<string> changed = now.Keys.Union(before.Keys, StringComparer.Ordinal)
            .Select(c => (Class: c, Growth: now.GetValueOrDefault(c) - before.GetValueOrDefault(c)))
            .Where(c => c.Growth != 0)
            .OrderByDescending(c => Math.Abs(c.Growth)).ThenBy(c => c.Class, StringComparer.Ordinal)
            .Select(c => c.Growth.ToString("+0;-0", CultureInfo.InvariantCulture) + " " + c.Class);
        Run.Log("handles, " + leg + ": windows " + name + ", " + before.Values.Sum().ToString(CultureInfo.InvariantCulture) + " -> "
            + now.Values.Sum().ToString(CultureInfo.InvariantCulture) + ": " + string.Join(", ", changed));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public async Task EachToolOfTheServer_Alone()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "tools";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-tools", out _);
        using TestSignature signature = TestSignature.Create(Run.Marker, withPicture: false);
        using (Q149OutlookClient looker = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false))
        {
            Begins(Leg, looker);
        }

        int pid = OnlyOutlook();
        ProcessHandleReading first = ProcessHandleCensus.Read(pid);
        string inbox = FolderOf(LiveComposeProbe.Inbox);
        string sent = FolderOf(SentItems);
        await using McpStdioClient server = await StartServer();
        IReadOnlyList<string> hits = await WarmUp(server, Leg, source);
        await ReadingTools(server, Leg, source, inbox, hits);
        List<string> fresh = new();
        IReadOnlyList<string> replies = await HiddenDraftTools(server, Leg, source, fresh);
        string moving = await MoveTool(server, Leg, source, inbox, sent);

        // The tools that show a window, which an Outlook without one is not asked for.
        using (Q149OutlookClient closer = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false))
        {
            await Tool(Leg, "closing a window that is not there", 10, _ => Task.FromResult(LiveHuntDerivedDraftTests.CloseDisplayed(closer, moving)));
            await Tool(Leg, "open_in_outlook, its window closed", 10, async i =>
            {
                _ = await server.CallToolAsync("open_in_outlook", new { id = moving });
                return LiveHuntDerivedDraftTests.CloseDisplayed(closer, moving);
            });
            await Tool(Leg, "reply_draft shown, its window closed", 10, async i =>
            {
                string shown = await Draft(server, "reply_draft", new { id = moving, body = "Shown " + i.ToString(CultureInfo.InvariantCulture), display = true });
                fresh.Add(shown);
                return LiveHuntDerivedDraftTests.CloseDisplayed(closer, shown);
            });
        }

        await DiscardTool(server, Leg, replies);
        await SignedReplies(server, Leg, moving, signature.Name, fresh);
        await TheServerEnds(server, Leg, first, pid);
    }

    /// <summary>
    /// <see cref="EachToolOfTheServer_Alone"/> in an Outlook that COM started and that has no window - the maintainer's own
    /// Outlook runs that way - every tool but the ones that show a window, and the server ended and Outlook read again. The
    /// test's own lifetime pin holds that Outlook up (<see cref="WithoutAWindow"/>), so the product makes none, and the
    /// server's end does not end Outlook with it, as the last session's close of the product's own pin would (Q118 (a)).
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public async Task EachToolOfTheServer_InAnOutlookWithoutAWindow()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "tools-no-window";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-tools-no-window", out _);
        using TestSignature signature = TestSignature.Create(Run.Marker, withPicture: false);
        string inbox = FolderOf(LiveComposeProbe.Inbox);
        string sent = FolderOf(SentItems);
        await WithoutAWindow(async holder =>
        {
            Begins(Leg, holder);
            int pid = OnlyOutlook();
            ProcessHandleReading first = ProcessHandleCensus.Read(pid);
            await using McpStdioClient server = await StartServer();
            IReadOnlyList<string> hits = await WarmUp(server, Leg, source);
            await ReadingTools(server, Leg, source, inbox, hits);
            List<string> fresh = new();
            IReadOnlyList<string> replies = await HiddenDraftTools(server, Leg, source, fresh);
            string moving = await MoveTool(server, Leg, source, inbox, sent);
            await DiscardTool(server, Leg, replies);
            await SignedReplies(server, Leg, moving, signature.Name, fresh);
            await TheServerEnds(server, Leg, first, pid);
        });
    }

    /// <summary>The real server over stdio, as the tools legs use it, its gate for the writing tools primed.</summary>
    private static async Task<McpStdioClient> StartServer()
    {
        McpStdioClient server = await McpStdioClient.StartAndInitializeAsync(
            TimeSpan.FromMinutes(100), environment: null, McpStdioClient.OutlookReachingToolsAllowed);
        try
        {
            await server.PrimeWritingRulesGateAsync();
            return server;
        }
        catch
        {
            await server.DisposeAsync();
            throw;
        }
    }

    /// <summary>
    /// A server leg's first calls, unmeasured, as in the plain leg: one draft once Outlook has settled, one thread, and the
    /// search for the mails the reads read.
    /// </summary>
    private async Task<IReadOnlyList<string>> WarmUp(McpStdioClient server, string leg, string source)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "handles warm-up reply_draft, " + leg);
        _ = await DraftOnceOutlookHasSettled(server, "reply_draft", new { id = source, body = "warm-up " + Run.Marker, display = false });
        _ = await server.CallToolAsync("thread", new { id = source });
        JsonElement found = await server.CallToolAsync("search", new { query = Run.Settings.ProbeTerm, top = 50 });
        List<string> hits = found.GetProperty("hits").EnumerateArray().Select(h => h.GetProperty("id").GetString()!).ToList();
        Run.Log("handles, " + leg + ": the probe term gave " + hits.Count.ToString(CultureInfo.InvariantCulture) + " hit(s) to read");
        return hits;
    }

    /// <summary>The tools that only read, each alone, as both server legs call them.</summary>
    private async Task ReadingTools(McpStdioClient server, string leg, string source, string inbox, IReadOnlyList<string> hits)
    {
        await Tool(leg, "nothing", 1, _ => Task.Delay(5_000));
        await Tool(leg, "outlook_health", 20, _ => server.CallToolAsync("outlook_health", new { }));
        await Tool(leg, "list_accounts", 20, _ => server.CallToolAsync("list_accounts", new { }));
        await Tool(leg, "list_folders", 20, _ => server.CallToolAsync("list_folders", new { }));
        await Tool(leg, "find_folder", 20, _ => server.CallToolAsync("find_folder", new { name = "Inbox" }));
        await Tool(leg, "search, one after the other", 20, i => server.CallToolAsync("search", new { query = Run.Settings.ProbeTerm, top = 5 + i }));
        await Tool(leg, "search, a new look at the newest mail each", 8, async _ =>
        {
            await Task.Delay(12_000);
            return await server.CallToolAsync("search", new { query = Run.Settings.ProbeTerm, top = 25 });
        });
        await Tool(leg, "search of one folder", 10, _ => server.CallToolAsync("search", new { query = Run.Settings.ProbeTerm, folder_id = inbox, include_subfolders = false }));
        if (hits.Count > 0)
        {
            await Tool(leg, "read, a mail each", hits.Count, i => server.CallToolAsync("read", new { id = hits[i] }));
            await Tool(leg, "read, the same mails again", hits.Count, i => server.CallToolAsync("read", new { id = hits[i] }));
        }

        await Tool(leg, "read, one mail again and again", 30, _ => server.CallToolAsync("read", new { id = source }));
        await Tool(leg, "thread", 30, _ => server.CallToolAsync("thread", new { id = source }));
        await Tool(leg, "list_signatures", 10, _ => server.CallToolAsync("list_signatures", new { }));
    }

    /// <summary>
    /// The draft tools that show nothing, each alone, as both server legs call them; every draft the run's own, tagged and in
    /// its ledger. Gives the replies, which update_draft rewrites and discard_draft ends; the other drafts go to
    /// <paramref name="fresh"/>.
    /// </summary>
    private async Task<IReadOnlyList<string>> HiddenDraftTools(McpStdioClient server, string leg, string source, List<string> fresh)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "handles: the draft tools, " + leg);
        List<string> replies = new();
        await Tool(leg, "new_draft", 20, async i => fresh.Add(await Draft(server, "new_draft", new
        {
            account = Run.HubAddress,
            to = Run.HubAddress,
            subject = Run.TaggedSubject("handles new " + leg + " " + i.ToString(CultureInfo.InvariantCulture)),
            body = "New " + i.ToString(CultureInfo.InvariantCulture),
            display = false,
        })));
        await Tool(leg, "reply_draft", 20, async i => replies.Add(await Draft(server, "reply_draft", new { id = source, body = "Reply " + i.ToString(CultureInfo.InvariantCulture), display = false })));
        await Tool(leg, "replyall_draft", 20, async i => fresh.Add(await Draft(server, "replyall_draft", new { id = source, body = "Reply all " + i.ToString(CultureInfo.InvariantCulture), display = false })));
        await Tool(leg, "forward_draft", 20, async i => fresh.Add(await Draft(server, "forward_draft", new { id = source, to = Run.HubAddress, body = "Forward " + i.ToString(CultureInfo.InvariantCulture), display = false })));
        await Tool(leg, "update_draft, the text", 20, async i => _ = await Draft(server, "update_draft", new { id = replies[i], body = "Again " + i.ToString(CultureInfo.InvariantCulture), display = false }));
        await Tool(leg, "update_draft, the importance alone", 20, async i => _ = await Draft(server, "update_draft", new { id = replies[i], importance = "high", display = false }));
        await Tool(leg, "read, a draft each", 20, i => server.CallToolAsync("read", new { id = fresh[i] }));
        return replies;
    }

    /// <summary>move_mail, alone: the leg's own source moved between Sent Items and the Inbox, twenty times. Gives its last EntryID.</summary>
    private async Task<string> MoveTool(McpStdioClient server, string leg, string source, string inbox, string sent)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Move, "handles: move_mail, " + leg);
        string moving = source;
        await Tool(leg, "move_mail", 20, async i =>
        {
            JsonElement moved = await server.CallToolAsync("move_mail", new { ids = new[] { moving }, folder_id = i % 2 == 0 ? sent : inbox });
            moving = moved.GetProperty("items").EnumerateArray().Single().GetProperty("newEntryId").GetString()
                ?? throw new InvalidOperationException("move_mail gave no new EntryID.");
            Run.Allow(moving);
        });
        return moving;
    }

    /// <summary>discard_draft, alone, on the leg's twenty replies.</summary>
    private async Task DiscardTool(McpStdioClient server, string leg, IReadOnlyList<string> replies)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Delete, "handles: discard_draft, " + leg);
        await Tool(leg, "discard_draft", 20, i => server.CallToolAsync("discard_draft", new { id = replies[i] }));
    }

    /// <summary>
    /// reply_draft naming a signature, alone. Last in a server leg, and nothing opens a draft after it: a signature in play and
    /// a draft re-opened between two calls is what the crash of runbook 4.15 needs.
    /// </summary>
    private async Task SignedReplies(McpStdioClient server, string leg, string source, string signature, List<string> fresh)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "handles: reply_draft with a signature, " + leg);
        await Tool(leg, "reply_draft with a signature", 20, async i => fresh.Add(await Draft(server, "reply_draft", new { id = source, body = "Signed " + i.ToString(CultureInfo.InvariantCulture), display = false, signature })));
    }

    /// <summary>
    /// A server leg's end: Outlook read against the leg's first reading before the server ends, ten seconds after the server
    /// and its COM host ended - what drops then was held by the COM host's references - and after four idle minutes more.
    /// </summary>
    private async Task TheServerEnds(McpStdioClient server, string leg, ProcessHandleReading first, int pid)
    {
        Reading(leg, "before the server ends", first, pid);
        Assert.True(await server.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)), "the server must exit when its stdin closes");
        await Task.Delay(TimeSpan.FromSeconds(10));
        Reading(leg, "ten seconds after the server and its COM host ended", first, pid);
        await Task.Delay(IdleWait);
        Reading(leg, "after four idle minutes more", first, pid);
    }

    /// <summary>
    /// Whether a call slows down as Outlook's events grow: three calls timed, then about ten thousand events left behind by
    /// 2,500 replies nobody saves - so that nothing else grows, no item is made - timed in five steps of 500, and the three
    /// calls timed again. Beside them a write that leaves nothing behind and makes no item, a saved reply's HTML rewritten:
    /// three times half a minute apart with nothing growing, what time alone does to it, and once after each step of 500.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void TheSlowdown_BeforeAndAfterTenThousandEvents()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "slowdown";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-slowdown", out _);
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        Begins(Leg, client);
        string store = Q149Drafts.HubStoreId(Run, client);
        List<string> replies = new() { SaveDerived(client, source, store, forward: false, 0) };
        OnDraft(client, replies[0], store, DraftStep.FormPage, 0);
        foreach (string when in new[] { "before", "after" })
        {
            int made = replies.Count;
            Step(Leg, "reply, saved and released, " + when, 30, i => replies.Add(SaveDerived(client, source, store, forward: false, made + i)));
            Step(Leg, "a saved reply: " + Describe(DraftStep.FormPage) + ", " + when, 30, i => OnDraft(client, replies[made + i], store, DraftStep.FormPage, i));
            Plain(client, Leg, "open a mail, read its HTML, " + when, 30, (app, ns, i) => WithItem(ns, source, store, item => _ = (string?)((dynamic)item).HTMLBody));
            if (when == "before")
            {
                for (int round = 1; round <= 3; round++)
                {
                    Step(Leg, "a saved reply: its HTML rewritten and saved, nothing growing, round " + round.ToString(CultureInfo.InvariantCulture), 30, i => Rewrite(client, replies[made + i], store, i));
                    Step(Leg, "nothing, half a minute", 1, _ => Thread.Sleep(30_000));
                }

                for (int part = 1; part <= 5; part++)
                {
                    Plain(client, Leg, "reply, released unsaved, 500 more, part " + part.ToString(CultureInfo.InvariantCulture), 500, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Reply())));
                    Step(Leg, "a saved reply: its HTML rewritten and saved, after part " + part.ToString(CultureInfo.InvariantCulture), 30, i => Rewrite(client, replies[made + i], store, i));
                }
            }
        }
    }

    /// <summary>
    /// The calls that left events behind in a windowed Outlook - Reply, Forward, an inspector on a saved reply, with and
    /// without its form page - and the inspector-free HTML rewrite beside them, in an Outlook that COM started and that has no
    /// window, as the server's own start makes one (the maintainer's own Outlook runs that way), held up by the lifetime pin
    /// the product makes in it (<see cref="StartWithoutAWindow"/>). Word's editor is left out: an Outlook without a window
    /// gives it only through the product's promotion.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public async Task TheCallsThatGrow_InAnOutlookWithoutAWindow()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "grow-no-window";
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-grow", out _);
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        await WithoutAWindow(client =>
        {
            Begins(Leg, client);
            string store = Q149Drafts.HubStoreId(Run, client);
            List<string> replies = new() { SaveDerived(client, source, store, forward: false, 0) };
            OnDraft(client, replies[0], store, DraftStep.FormPage, 0);

            Step(Leg, "nothing", 1, _ => Thread.Sleep(5_000));
            Plain(client, Leg, "reply, released unsaved", 20, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Reply())));
            Plain(client, Leg, "forward, released unsaved", 20, (app, ns, i) => WithItem(ns, source, store, item => Q149Com.Release((object?)((dynamic)item).Forward())));
            Step(Leg, "reply, saved and released", 20, i => replies.Add(SaveDerived(client, source, store, forward: false, i + 1)));
            Step(Leg, "a saved reply: " + Describe(DraftStep.Inspector), 20, i => OnDraft(client, replies[1 + i], store, DraftStep.Inspector, i));
            Step(Leg, "a saved reply: " + Describe(DraftStep.FormPage), 20, i => OnDraft(client, replies[1 + i], store, DraftStep.FormPage, i));
            Step(Leg, "a saved reply: its HTML rewritten and saved, no inspector", 20, i => Rewrite(client, replies[1 + i], store, i));
            Step(Leg, "nothing, a minute", 1, _ => Thread.Sleep(60_000));
            return Task.CompletedTask;
        });
    }

    /// <summary>
    /// One leg in an Outlook that COM started and that has no window (<see cref="StartWithoutAWindow"/>), let go of after it
    /// (<see cref="LetGoWithoutAWindow"/>), and Outlook's window put up again (<see cref="WindowUpAgain"/>), as the next leg
    /// and the sweep expect - after a leg that failed too, where a failure to put it up is only logged, so that the leg's own
    /// failure is the one reported.
    /// </summary>
    private async Task WithoutAWindow(Func<Q149OutlookClient, Task> leg)
    {
        Q149OutlookClient holder = StartWithoutAWindow();
        bool done = false;
        try
        {
            await leg(holder);
            done = true;
        }
        finally
        {
            LetGoWithoutAWindow(holder);
            if (done)
            {
                WindowUpAgain();
            }
            else
            {
                try
                {
                    WindowUpAgain();
                }
                catch (Exception ex) when (ex is InvalidOperationException or TimeoutException || OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
                {
                    Run.Log("handles: after the leg failed, Outlook's window was not put up again (" + ex.GetType().Name + ": " + ex.Message + ")");
                }
            }
        }
    }

    /// <summary>
    /// An Outlook that COM starts and that has no window, as the server's own start makes one: the running one stopped the
    /// graceful way - the leg's source needed a window to be sent from - a client of the test's own attached, which starts
    /// it, and the lifetime pin the product makes in such an Outlook, an Explorer never displayed
    /// (<see cref="ComposeSurface.TryPinProcess"/>), held by that client. Without a pin the close of an inspector ends an
    /// Outlook without a window, the inspector activated or not (Q149's cell L2: 10 of 10 on each guest), and so would the
    /// leg's first one; with the test's pin the product makes none of its own.
    /// </summary>
    private Q149OutlookClient StartWithoutAWindow()
    {
        _fixture.ReleaseService();
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: true);
        try
        {
            _pin = client.Run<object>((app, ns) => ComposeSurface.TryPinProcess((object)app, (object)ns, out string? error)
                ?? throw new InvalidOperationException("No lifetime pin: " + (error ?? "Outlook has an Explorer already, so it is not an Outlook without a window") + "."));
            return client;
        }
        catch
        {
            client.Dispose();
            throw;
        }
    }

    /// <summary>
    /// The end of a leg <see cref="StartWithoutAWindow"/> began: the pin released and never closed - closing the last
    /// Explorer ends an Outlook without a window, and the tests end Outlook only through their graceful stop - and the client
    /// let go, both standing aside for an Outlook that has ended.
    /// </summary>
    private void LetGoWithoutAWindow(Q149OutlookClient client)
    {
        object? pin = _pin;
        _pin = null;
        try
        {
            _ = client.Run<object?>((app, ns) =>
            {
                ComposeSurface.ForgetPin(pin);
                Q149Com.Release(pin);
                return null;
            });
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
        {
            Run.Log("handles: the pin's release failed (" + ex.GetType().Name + ") - its Outlook had ended");
        }

        try
        {
            client.Dispose();
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) || LiveOutlookRestart.IsSessionGone(ex))
        {
            Run.Log("handles: the client's release failed (" + ex.GetType().Name + ") - its Outlook had ended");
        }
    }

    /// <summary>
    /// A leg in an Outlook without a window ends with Outlook's window up again, as it began: the product lets go first, the
    /// window-less Outlook is stopped through the shared graceful stop, and Outlook is started the way a user starts it.
    /// </summary>
    private void WindowUpAgain()
    {
        _fixture.ReleaseService();
        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
    }

    /// <summary>The lifetime pin of the leg <see cref="StartWithoutAWindow"/> began, until <see cref="LetGoWithoutAWindow"/>.</summary>
    private object? _pin;

    /// <summary>A line written into one of this run's saved drafts' HTML and the draft saved, with no inspector (<see cref="Q149Drafts.RewriteHtml"/>).</summary>
    private void Rewrite(Q149OutlookClient client, string entryId, string store, int i)
    {
        string line = "<p>Rewritten " + i.ToString(CultureInfo.InvariantCulture) + "</p>";
        _ = Q149Drafts.RewriteHtml(Run, client, entryId, store, html =>
        {
            int end = html.IndexOf("</body", StringComparison.OrdinalIgnoreCase);
            return end < 0 ? html + line : html.Insert(end, line);
        });
    }

    /// <summary>
    /// Every way the object model offers to get at a mail, alone, and then one of them a thousand times: which way leaves
    /// handles behind, and whether a call takes longer the more of them there are.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void OpeningAMail_EachWay()
    {
        if (_fixture.Begin(_output))
        {
            OpenEachWay("opens", windowless: false);
        }
    }

    /// <summary><see cref="OpeningAMail_EachWay"/> in an Outlook that COM started and that has no window, as the server's own start makes one.</summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void OpeningAMail_EachWay_InAnOutlookWithoutAWindow()
    {
        if (_fixture.Begin(_output))
        {
            OpenEachWay("opens-no-window", windowless: true);
        }
    }

    private void OpenEachWay(string leg, bool windowless)
    {
        FreshWindowedOutlook();
        string source = Q149Drafts.SeedSelfSentSource(Run, "handles-opens", out _);
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        if (windowless)
        {
            // The source needed a window to be sent from; what is measured is the Outlook this client starts by COM.
            LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        }

        using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: windowless);
        Begins(leg, client);
        string store = Q149Drafts.HubStoreId(Run, client);
        string inbox = string.Empty;
        string bySubject = "[Subject] = \"" + Run.TaggedSubject("handles-opens") + "\"";
        Plain(client, leg, "warm-up: each way once", 1, (app, ns, i) =>
        {
            WithItem(ns, source, store, item => _ = (string?)((dynamic)item).Subject);
            WithFolder(ns, LiveComposeProbe.Inbox, folder =>
            {
                inbox = (string)((dynamic)folder).EntryID;
                WithFound(folder, bySubject, restrict: false, item => { });
                WithFound(folder, bySubject, restrict: true, item => { });
            });
        });

        Step(leg, "nothing", 1, _ => Thread.Sleep(5_000));
        Plain(client, leg, "GetItemFromID with the store", 30, (app, ns, i) => WithItem(ns, source, store, item => { }));
        Plain(client, leg, "GetItemFromID without the store", 30, (app, ns, i) => WithItem(ns, source, null, item => { }));
        Plain(client, leg, "GetItemFromID, then Close(olDiscard) on the item", 30, (app, ns, i) => WithItem(ns, source, store, item => ((dynamic)item).Close(LiveComposeProbe.OlDiscard)));
        Plain(client, leg, "GetItemFromID while the same mail is held open, all held at once", 30, (app, ns, i) => HoldFirst(ns, source, store, i, 30));
        Plain(client, leg, "the same mail read thirty times, opened once", 1, (app, ns, i) => WithItem(ns, source, store, item =>
        {
            for (int n = 0; n < 30; n++)
            {
                _ = (string?)((dynamic)item).HTMLBody;
            }
        }));
        Plain(client, leg, "GetFolderFromID, the Inbox", 30, (app, ns, i) => Q149Com.Release((object?)((dynamic)ns).GetFolderFromID(inbox, store)));
        Plain(client, leg, "GetStoreFromID", 30, (app, ns, i) => Q149Com.Release((object?)((dynamic)ns).GetStoreFromID(store)));
        Plain(client, leg, "the Inbox's Items.Find by the subject", 30, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => WithFound(folder, bySubject, restrict: false, item => { })));
        Plain(client, leg, "the Inbox's Items.Restrict by the subject, the first", 30, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => WithFound(folder, bySubject, restrict: true, item => { })));
        Plain(client, leg, "the Inbox's Items, its first by place", 30, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => ReadItems(folder, 1)));
        Plain(client, leg, "the Inbox's Items counted, none opened", 30, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => ReadItems(folder, 0)));
        Plain(client, leg, "the Inbox's table by the subject", 30, (app, ns, i) => WithFolder(ns, LiveComposeProbe.Inbox, folder => Q149Com.Release((object?)((dynamic)folder).GetTable(bySubject))));

        for (int round = 1; round <= 5; round++)
        {
            Plain(client, leg, "GetItemFromID with the store, hundreds " + round.ToString(CultureInfo.InvariantCulture), 200, (app, ns, i) => WithItem(ns, source, store, item => _ = (string?)((dynamic)item).Subject));
        }

        Step(leg, "nothing, a minute", 1, _ => Thread.Sleep(60_000));
    }

    /// <summary>Opens the same mail once more a call and holds every one, releasing them all with the last.</summary>
    private void HoldFirst(object ns, string entryId, string store, int i, int calls)
    {
        _held.Add((object)((dynamic)ns).GetItemFromID(entryId, store));
        if (i == calls - 1)
        {
            _held.ForEach(Q149Com.Release);
            _held.Clear();
        }
    }

    private readonly List<object> _held = new();

    /// <summary>The first item of a folder that a Jet filter finds, by Items.Find or by Items.Restrict, handed over and released.</summary>
    private static void WithFound(object folder, string filter, bool restrict, Action<object> use)
    {
        object? items = null;
        object? restricted = null;
        object? item = null;
        try
        {
            items = ((dynamic)folder).Items;
            if (restrict)
            {
                restricted = ((dynamic)items!).Restrict(filter);
                item = ((dynamic)restricted!).GetFirst();
            }
            else
            {
                item = ((dynamic)items!).Find(filter);
            }

            use(item ?? throw new InvalidOperationException("The filter found nothing in the folder."));
        }
        finally
        {
            Q149Com.Release(item);
            Q149Com.Release(restricted);
            Q149Com.Release(items);
        }
    }

    /// <summary>What one plain step does to a saved draft of this run's own, each including what the one before it does.</summary>
    private enum DraftStep
    {
        /// <summary>GetItemFromID, and the item released.</summary>
        Open,

        /// <summary>Open, then Save with nothing changed.</summary>
        Save,

        /// <summary>Open, GetInspector, Close(olDiscard).</summary>
        Inspector,

        /// <summary>Inspector, with WordEditor read before the close and no form page.</summary>
        EditorAlone,

        /// <summary>Inspector, with ModifiedFormPages.Add("Message") before the close.</summary>
        FormPage,

        /// <summary>FormPage, with WordEditor read before the close.</summary>
        Editor,

        /// <summary>Editor, a line written, and Close(olSave).</summary>
        EditAndSave,

        /// <summary>Open, Display, Close(olDiscard) on its inspector.</summary>
        Display,

        /// <summary>Display, with the window left standing for <see cref="ShownFor"/> before the close.</summary>
        Show,
    }

    private static string Describe(DraftStep step) => step switch
    {
        DraftStep.Open => "opened and released",
        DraftStep.Save => "opened and saved",
        DraftStep.Inspector => "GetInspector, closed discarding",
        DraftStep.EditorAlone => "GetInspector and Word's editor, no form page, closed discarding",
        DraftStep.FormPage => "GetInspector and the form page, closed discarding",
        DraftStep.Editor => "GetInspector, the form page and Word's editor, closed discarding",
        DraftStep.EditAndSave => "edited in Word's editor, closed saving",
        DraftStep.Display => "displayed, closed discarding",
        DraftStep.Show => "shown for two seconds, closed discarding",
        _ => step.ToString(),
    };

    /// <summary>One <see cref="DraftStep"/> on one draft this run made, every reference released at once.</summary>
    private void OnDraft(Q149OutlookClient client, string entryId, string store, DraftStep step, int i)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "handles: a step on a saved draft");
        client.Run<object?>((app, ns) =>
        {
            WithItem((object)ns, entryId, store, item =>
            {
                Q149Drafts.RequireOwnUnsentDraft(Run, (dynamic)item);
                if (step == DraftStep.Save)
                {
                    ((dynamic)item).Save();
                }

                if (step is DraftStep.Open or DraftStep.Save)
                {
                    return;
                }

                if (step is DraftStep.Display or DraftStep.Show)
                {
                    ((dynamic)item).Display(false);
                }

                object inspector = ((dynamic)item).GetInspector;
                object? document = null;
                bool save = false;
                try
                {
                    if (step == DraftStep.Show)
                    {
                        Thread.Sleep(ShownFor);
                        if (LivePaneTests.PaneControls.Find(LiveComposeProbe.WindowOf(inspector), "WindowsForms10.BUTTON", "Edit current draft") != IntPtr.Zero)
                        {
                            _windowsWithThePane++;
                        }
                    }

                    if (step is DraftStep.FormPage or DraftStep.Editor or DraftStep.EditAndSave)
                    {
                        Q149Editor.AddMessageFormPage(inspector, new Q149Attempt("handles-form-page", i));
                    }

                    if (step is DraftStep.Editor or DraftStep.EditAndSave or DraftStep.EditorAlone)
                    {
                        Q149EditorRead read = Q149Editor.ReadEditor(inspector, 2_000, 250);
                        document = read.Document ?? throw new InvalidOperationException("No Word editor: " + Q149Editor.DescribeRead(read));
                    }

                    if (step == DraftStep.EditAndSave)
                    {
                        LiveHuntDerivedDraftTests.InsertAtTheStart(document!, "Line " + i.ToString(CultureInfo.InvariantCulture));
                        save = true;
                    }
                }
                finally
                {
                    ((dynamic)inspector).Close(save ? LiveComposeProbe.OlSave : LiveComposeProbe.OlDiscard);
                    Q149Com.Release(document);
                    Q149Com.Release(inspector);
                }
            });
            return null;
        });
    }

    /// <summary>A reply or forward the object model makes and saves, no inspector (<see cref="Q149Drafts.CreateDerivedWithoutInspector"/>).</summary>
    private string SaveDerived(Q149OutlookClient client, string source, string store, bool forward, int i)
    {
        return Q149Drafts.CreateDerivedWithoutInspector(Run, client, source, store, forward, "handles-" + i.ToString(CultureInfo.InvariantCulture)).EntryId;
    }

    /// <summary>Opens an item by its EntryID - from its store, or from whichever has it when none is given - hands it over and releases it.</summary>
    private static void WithItem(object ns, string entryId, string? store, Action<object> use)
    {
        object item = store == null ? ((dynamic)ns).GetItemFromID(entryId) : ((dynamic)ns).GetItemFromID(entryId, store);
        try
        {
            use(item);
        }
        finally
        {
            Q149Com.Release(item);
        }
    }

    /// <summary>Opens one of the hub's default folders, hands it over and releases it.</summary>
    private void WithFolder(object ns, int defaultFolder, Action<object> use)
    {
        object store = Q149Drafts.FindStore((dynamic)ns, Run.Hub) ?? throw new InvalidOperationException("The hub store is not in the profile.");
        object? folder = null;
        try
        {
            folder = ((dynamic)store).GetDefaultFolder(defaultFolder);
            use(folder!);
        }
        finally
        {
            Q149Com.Release(folder);
            Q149Com.Release(store);
        }
    }

    private static void ReadTable(object folder)
    {
        object? table = null;
        try
        {
            table = ((dynamic)folder).GetTable();
            for (int n = 0; n < 50 && !(bool)((dynamic)table!).EndOfTable; n++)
            {
                Q149Com.Release((object?)((dynamic)table!).GetNextRow());
            }
        }
        finally
        {
            Q149Com.Release(table);
        }
    }

    private static void ReadItems(object folder, int most)
    {
        object? items = null;
        try
        {
            items = ((dynamic)folder).Items;
            int count = Math.Min(most, (int)((dynamic)items!).Count);
            for (int n = 1; n <= count; n++)
            {
                object? item = ((dynamic)items!)[n];
                try
                {
                    _ = (string?)((dynamic)item!).EntryID;
                }
                finally
                {
                    Q149Com.Release(item);
                }
            }
        }
        finally
        {
            Q149Com.Release(items);
        }
    }

    private static void WalkConversation(object item)
    {
        object? conversation = null;
        object? table = null;
        try
        {
            conversation = ((dynamic)item).GetConversation();
            if (conversation == null)
            {
                return;
            }

            table = ((dynamic)conversation).GetTable();
            while (!(bool)((dynamic)table!).EndOfTable)
            {
                Q149Com.Release((object?)((dynamic)table!).GetNextRow());
            }
        }
        finally
        {
            Q149Com.Release(table);
            Q149Com.Release(conversation);
        }
    }

    /// <summary>Every store of the profile through the walker every walk shares (question 243), and each one's top folders.</summary>
    private static void WalkStores(object ns)
    {
        object? storeList = null;
        try
        {
            storeList = ((dynamic)ns).Stores;
            foreach (StoreSlot slot in StoreWalker.Walk(storeList!))
            {
                if (!slot.Opened)
                {
                    continue;
                }

                object? root = null;
                object? folders = null;
                try
                {
                    root = ((dynamic)slot.Store!).GetRootFolder();
                    folders = ((dynamic)root!).Folders;
                    int children = (int)((dynamic)folders!).Count;
                    for (int k = 1; k <= children; k++)
                    {
                        Q149Com.Release((object?)((dynamic)folders!)[k]);
                    }
                }
                finally
                {
                    Q149Com.Release(folders);
                    Q149Com.Release(root);
                }
            }
        }
        finally
        {
            Q149Com.Release(storeList);
        }
    }

    /// <summary>One draft tool's call: its result's EntryID, recorded for the sweep. A tool error stops the test.</summary>
    private async Task<string> Draft(McpStdioClient server, string tool, object arguments)
    {
        (JsonElement answer, bool isError) = await server.CallToolWithIsErrorAsync(tool, arguments);
        return Recorded(tool, answer, isError);
    }

    /// <summary>
    /// The first draft in an Outlook the test has just started. The product opens no mailbox in an Outlook younger than
    /// <see cref="OutlookStartPolicy.MinimumAgeMilliseconds"/>, nor before the add-in has stamped and Outlook's main thread
    /// is idle (Q175 (a)), and answers OutlookStarting at once; so the call is made again, five seconds apart, for as long
    /// as starting may last (<see cref="OutlookStartPolicy.StartingLimitMilliseconds"/>) and half a minute more.
    /// </summary>
    private async Task<string> DraftOnceOutlookHasSettled(McpStdioClient server, string tool, object arguments)
    {
        Stopwatch waited = Stopwatch.StartNew();
        int refused = 0;
        while (true)
        {
            (JsonElement answer, bool isError) = await server.CallToolWithIsErrorAsync(tool, arguments);
            bool starting = answer.ValueKind == JsonValueKind.Object
                && answer.TryGetProperty("error", out JsonElement error)
                && error.ValueKind == JsonValueKind.Object
                && error.TryGetProperty("type", out JsonElement type)
                && type.ValueKind == JsonValueKind.String
                && type.GetString() == "OutlookStarting";
            if (!starting || waited.ElapsedMilliseconds >= OutlookStartPolicy.StartingLimitMilliseconds + 30_000)
            {
                Run.Log("handles: " + tool + " answered OutlookStarting " + refused.ToString(CultureInfo.InvariantCulture)
                    + " time(s) before it was answered, " + (waited.ElapsedMilliseconds / 1000).ToString(CultureInfo.InvariantCulture) + " s");
                return Recorded(tool, answer, isError);
            }

            refused++;
            await Task.Delay(5_000);
        }
    }

    /// <summary>A draft tool's answer: its EntryID, recorded for the sweep. A tool error stops the test.</summary>
    private string Recorded(string tool, JsonElement answer, bool isError)
    {
        if (isError || !answer.TryGetProperty("entryId", out JsonElement id) || id.GetString() is not { Length: > 0 } entryId)
        {
            throw new InvalidOperationException(tool + " made no draft: " + answer.GetRawText());
        }

        Run.Allow(entryId);
        return entryId;
    }

    /// <summary>The folder_id of one of the hub's default folders, computed as the product computes it (<see cref="OutlookIds"/>).</summary>
    private string FolderOf(int defaultFolder)
    {
        using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        string entryId = client.Run((app, ns) =>
        {
            string found = string.Empty;
            WithFolder((object)ns, defaultFolder, folder => found = (string)((dynamic)folder).EntryID);
            return found;
        });
        return OutlookIds.FolderIdFromEntryId(entryId)
            ?? throw new InvalidOperationException("Outlook gives no usable id for the hub's default folder " + defaultFolder.ToString(CultureInfo.InvariantCulture) + ".");
    }

    /// <summary>An Outlook of the test's own, with its window: the running one ended the graceful way, a new one started.</summary>
    private void FreshWindowedOutlook()
    {
        _fixture.ReleaseService();
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
    }

    /// <summary>
    /// The leg's first line: which Outlook it measures - its process, whether COM started it (-Embedding, no window), and
    /// whether OutlookAI's add-in is connected in it, which a run with -WithoutAddIn turns off - and its handles by type.
    /// </summary>
    private void Begins(string leg, Q149OutlookClient client)
    {
        int pid = OnlyOutlook();
        string? commandLine = Q149Native.TryReadCommandLine(pid);
        ProcessHandleReading now = ProcessHandleCensus.Read(pid);
        Q149Attempt line = new("S5-handles-" + leg + "-outlook", 0);
        line.Set("pid", pid)
            .Set("embedding", commandLine == null ? null : commandLine.Contains("Embedding", StringComparison.OrdinalIgnoreCase))
            .Set("addIn", LiveHuntDerivedDraftTests.AddInState(client))
            .Set("handles", now.Total)
            .Set("byType", now.ByType)
            .Set("threads", now.Threads)
            .Set("privateMB", now.PrivateMegabytes);
        Run.Write(line);
    }

    private static int OnlyOutlook()
    {
        IReadOnlyList<int> running = LiveOutlookRestart.OutlookProcessIds();
        return running.Count == 1
            ? running[0]
            : throw new InvalidOperationException(running.Count.ToString(CultureInfo.InvariantCulture) + " OUTLOOK.EXE run where one is measured.");
    }

    /// <summary>A step of plain calls, all on the client's own thread, one after the other.</summary>
    private void Plain(Q149OutlookClient client, string leg, string name, int calls, Action<object, object, int> call)
    {
        Measure(leg, name, calls, () => client.Run<object?>((app, ns) =>
        {
            for (int i = 0; i < calls; i++)
            {
                call((object)app, (object)ns, i);
            }

            return null;
        }, StepBudget));
    }

    private void Step(string leg, string name, int calls, Action<int> call)
    {
        Measure(leg, name, calls, () =>
        {
            for (int i = 0; i < calls; i++)
            {
                call(i);
            }
        });
    }

    /// <summary>One step: a reading, the calls, a reading, and the line that says what a call left in OUTLOOK.EXE.</summary>
    private void Measure(string leg, string name, int calls, Action all)
    {
        int pid = OnlyOutlook();
        ProcessHandleReading before = Settled(pid);
        Stopwatch clock = Stopwatch.StartNew();
        all();
        long ms = clock.ElapsedMilliseconds;
        Say(leg, name, calls, ms, pid, before, Settled(pid));
    }

    private Task Tool(string leg, string name, int calls, Func<int, Task<JsonElement>> call) => Tool(leg, name, calls, (Func<int, Task>)call);

    private Task Tool(string leg, string name, int calls, Func<int, Task<bool>> call) => Tool(leg, name, calls, (Func<int, Task>)call);

    /// <summary><see cref="Step(string, string, int, Action{int})"/> for calls that are awaited: the real server's.</summary>
    private async Task Tool(string leg, string name, int calls, Func<int, Task> call)
    {
        int pid = OnlyOutlook();
        ProcessHandleReading before = Settled(pid);
        Stopwatch clock = Stopwatch.StartNew();
        for (int i = 0; i < calls; i++)
        {
            await call(i);
        }

        long ms = clock.ElapsedMilliseconds;
        Say(leg, name, calls, ms, pid, before, Settled(pid));
    }

    /// <summary>A reading once this process has let go of everything it no longer uses and Outlook had a moment to follow.</summary>
    private static ProcessHandleReading Settled(int pid)
    {
        for (int n = 0; n < 2; n++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        Thread.Sleep(Settle);
        return ProcessHandleCensus.Read(pid);
    }

    /// <summary>A reading against the leg's first one, not over a count of calls.</summary>
    private void Reading(string leg, string name, ProcessHandleReading first, int pid)
    {
        Say(leg, name, 1, 0, pid, first, ProcessHandleCensus.Read(pid));
    }

    private void Say(string leg, string name, int calls, long ms, int pid, ProcessHandleReading before, ProcessHandleReading after)
    {
        IReadOnlyList<(string Type, int Growth)> growth = ProcessHandleCensus.Growth(before, after);
        int all = after.Total - before.Total;
        Q149Attempt line = new("S5-handles-" + leg, ++_step);
        line.Set("step", name)
            .Set("calls", calls)
            .Set("ms", ms)
            .Set("handles", after.Total)
            .Set("grew", all)
            .Set("perCall", Math.Round(all / (double)calls, 2))
            .Set("byType", growth.ToDictionary(g => g.Type, g => g.Growth, StringComparer.Ordinal))
            .Set("gdi", after.GdiObjects)
            .Set("user", after.UserObjects)
            .Set("threads", after.Threads)
            .Set("privateMB", after.PrivateMegabytes);
        IReadOnlyList<(string Name, int Count)> names = Names(pid, before, after, growth);
        if (names.Count > 0)
        {
            line.Set("names", names.Select(n => n.Count.ToString(CultureInfo.InvariantCulture) + " " + n.Name).ToArray());
        }

        Run.Write(line);
        Run.Log("handles, " + leg + ": " + name + " x" + calls.ToString(CultureInfo.InvariantCulture) + ": "
            + (all / (double)calls).ToString("0.00", CultureInfo.InvariantCulture) + " a call (" + ProcessHandleCensus.Describe(growth) + "), "
            + (ms / calls).ToString(CultureInfo.InvariantCulture) + " ms a call, " + after.Total.ToString(CultureInfo.InvariantCulture) + " in all; USER "
            + before.UserObjects.ToString(CultureInfo.InvariantCulture) + " -> " + after.UserObjects.ToString(CultureInfo.InvariantCulture) + ", GDI "
            + before.GdiObjects.ToString(CultureInfo.InvariantCulture) + " -> " + after.GdiObjects.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// What the handles that grew are called, for every type but events - which have no name here - whose count rose: the
    /// names of the handles that were not there before, most frequent first.
    /// </summary>
    private static IReadOnlyList<(string Name, int Count)> Names(int pid, ProcessHandleReading before, ProcessHandleReading after, IReadOnlyList<(string Type, int Growth)> growth)
    {
        HashSet<string> grown = growth.Where(g => g.Growth > 0 && g.Type is not ("Event" or "EtwRegistration")).Select(g => g.Type).ToHashSet(StringComparer.Ordinal);
        List<(string Name, int Count)> names = new();
        foreach (IGrouping<string, ProcessHandle> type in ProcessHandleCensus.New(before, after).Where(h => grown.Contains(h.Type)).GroupBy(h => h.Type, StringComparer.Ordinal))
        {
            names.AddRange(ProcessHandleCensus.NamesOf(pid, type.Take(400), TimeSpan.FromMilliseconds(300))
                .Take(6)
                .Select(n => (type.Key + " " + n.Name, n.Count)));
        }

        return names.OrderByDescending(n => n.Count).ToList();
    }
}
