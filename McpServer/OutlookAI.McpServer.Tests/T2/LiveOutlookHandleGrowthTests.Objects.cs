// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tests.T1;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether Outlook gives back what drafts with objects take. Windows reported OUTLOOK.EXE's growing memory
/// (RADAR_PRE_LEAK_64) in six live runs of 2026-12-29 and 30, each time during or just after the tests that put Office
/// objects and charts into drafts.
/// </summary>
public sealed partial class LiveOutlookHandleGrowthTests
{
    private const int Rounds = 30;

    /// <summary>How many rounds in which an Office object and a chart are made anew: each starts Excel's part of the work again.</summary>
    private const int FreshRounds = 15;

    private static readonly TimeSpan InThePane = TimeSpan.FromMinutes(3);

    /// <summary>The longest that a round waits for Excel to end, which it may not do before the draft's window closes.</summary>
    private static readonly TimeSpan ForExcel = TimeSpan.FromSeconds(20);

    /// <summary>RPC_S_CALL_FAILED and RPC_E_DISCONNECTED: the program that was called ended before it answered.</summary>
    private static readonly int[] ItEnded = { unchecked((int)0x800706BE), unchecked((int)0x80010108) };

    /// <summary>What Outlook has a program of its own for when it stands in a draft.</summary>
    private static readonly string[] OfficePrograms = { "EXCEL", "WINWORD", "GRAPH", "POWERPNT" };

    /// <summary>
    /// The same change thirty times in one Outlook, of a draft with text alone and of one with an Office object, a chart, two
    /// pictures and a floating text box: by update_draft, by the test's own hand in Word's editor, and by the pane in the
    /// draft's window. Beside the pane's change, the window opened and closed with nothing done in it. Outlook is read after
    /// every round, so that what levels off shows.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ADraftWithObjects_RoundAfterRound_BesideOneWithTextAlone()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "objects";
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-memory-" + Run.Marker)).FullName;
        try
        {
            string photo = Path.Combine(folder, "photo.jpg");
            string drawn = Path.Combine(folder, "drawn.png");
            File.WriteAllBytes(photo, SampleFiles.Photo(1600, 1200));
            File.WriteAllBytes(drawn, SampleFiles.Scene(400, 200, ImageFormat.Png));

            using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "", bodyAnswer: "Line one, edited\nLine two\nLine three");
            await using McpStdioClient server = await StartServer();
            using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
            Begins(Leg, client);
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "memory: drafts with objects and without");
            string store = Q149Drafts.HubStoreId(Run, client);
            string text = await Shown(server, "memory text");
            string objects = await Shown(server, "memory objects");
            string byHandText = await Shown(server, "memory text by hand");
            string byHandObjects = await Shown(server, "memory objects by hand");
            foreach (string id in new[] { text, byHandText })
            {
                InTheWindow(id, _ => { }, saveAndClose: true);
            }

            foreach (string id in new[] { objects, byHandObjects })
            {
                InTheWindow(id, document =>
                {
                    OpenDraftDocument.Insert(document, 3, "inline", (shapes, at) => shapes.AddPicture(photo, false, true, at));
                    OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(drawn, false, true, at));
                    OpenDraftDocument.Insert(document, 2, "floating", (shapes, at) => shapes.AddTextbox(1, 10, 10, 80, 30, at));
                    AddOfficeObjectAndChart(document, closeItsNumbers: false);
                }, saveAndClose: true);
            }

            // Everything once, unmeasured: what Outlook loads the first time is not growth.
            text = await Updated(server, text, 0, objectsKept: 0);
            objects = await Updated(server, objects, 0, objectsKept: 5);
            await EditedInThePane(client, standIn, store, text, 0);
            await EditedInThePane(client, standIn, store, objects, 0);
            int pid = OnlyOutlook();
            ProcessHandleReading first = Settled(pid);

            await Series(Leg, "update_draft, text alone", Rounds, async i => text = await Updated(server, text, i, objectsKept: 0));
            await Series(Leg, "update_draft, with objects", Rounds, async i => objects = await Updated(server, objects, i, objectsKept: 5));
            await Series(Leg, "by hand in Word's editor, text alone", Rounds, i => Done(() => OnDraft(client, byHandText, store, DraftStep.EditAndSave, i)));
            await Series(Leg, "by hand in Word's editor, with objects", Rounds, i => Done(() => OnDraft(client, byHandObjects, store, DraftStep.EditAndSave, i)));
            await Series(Leg, "the window opened and closed, text alone", Rounds, i => Done(() => OnDraft(client, text, store, DraftStep.Show, i)));
            await Series(Leg, "the window opened and closed, with objects", Rounds, i => Done(() => OnDraft(client, objects, store, DraftStep.Show, i)));
            await Series(Leg, "the pane's edit in the window, text alone", Rounds, i => EditedInThePane(client, standIn, store, text, i));
            await Series(Leg, "the pane's edit in the window, with objects", Rounds, i => EditedInThePane(client, standIn, store, objects, i));

            foreach ((int wait, int idle) in new[] { (1, 1), (4, 5) })
            {
                await Task.Delay(TimeSpan.FromMinutes(wait));
                Whole(Leg, "after " + idle.ToString(CultureInfo.InvariantCulture) + " idle minute(s)", first, pid);
            }

            Assert.True(await server.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)), "the server must exit when its stdin closes");
            await Task.Delay(TimeSpan.FromSeconds(10));
            Whole(Leg, "ten seconds after the server and its COM host ended", first, pid);
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    /// <summary>
    /// An Office object and a chart made anew in a draft's window, round after round, with nothing done to them and with the
    /// pane's edit of the draft they stand in.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public async Task ObjectsPutInAnew_RoundAfterRound_WithThePanesEditAndWithout()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        FreshWindowedOutlook();
        const string Leg = "new-objects";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "", bodyAnswer: "Line one, edited\nLine two\nLine three");
        using Q149OutlookClient client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        Begins(Leg, client);
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "memory: objects put in anew");
        string store = Q149Drafts.HubStoreId(Run, client);
        string id;
        await using (McpStdioClient server = await StartServer())
        {
            id = await Shown(server, "memory new objects");
        }

        InTheWindow(id, _ => { }, saveAndClose: true);
        await PutInAndEdited(0);
        int pid = OnlyOutlook();
        ProcessHandleReading first = Settled(pid);
        foreach (string half in new[] { "", ", again" })
        {
            await Series(Leg, "an Office object and a chart put in, no edit" + half, FreshRounds, i => WithTheWindow(client, store, id, _ => PutIn(id)));
            await Series(Leg, "an Office object and a chart put in, the pane's edit" + half, FreshRounds, PutInAndEdited);
        }

        await Task.Delay(TimeSpan.FromMinutes(1));
        Whole(Leg, "after 1 idle minute", first, pid);

        Task PutInAndEdited(int i) => WithTheWindow(client, store, id, window =>
        {
            PutIn(id);
            EditInThePane(standIn, window, i);
        });
    }

    private static Task Done(Action work)
    {
        work();
        return Task.CompletedTask;
    }

    /// <summary>A draft of three lines, in its open window, by the server's own tool.</summary>
    private async Task<string> Shown(McpStdioClient server, string label) => await Draft(server, "new_draft", new
    {
        account = Run.HubAddress,
        to = Run.HubAddress,
        subject = Run.TaggedSubject(label),
        body_html = "<p>Line one</p><p>Line two</p><p>Line three</p>",
        display = true,
        signature = "none",
    });

    private void InTheWindow(string entryId, Action<object> work, bool saveAndClose = false) =>
        Assert.True(LiveOutlookTestMailer.WorkInOpenDraft(Run.Hub, entryId, Run.Marker, work, saveAndClose), "no open window shows the draft");

    /// <summary>
    /// An Office object and a chart put in a draft's window, and some time for Excel to be done with them. A window closed
    /// without saving while Excel still had the numbers of a new chart crashed Outlook twice, in Office's own chart.dll and
    /// without a line of OutlookAI on the stack (LTSC 2024, 2026-12-30).
    /// </summary>
    private void PutIn(string entryId)
    {
        InTheWindow(entryId, document => AddOfficeObjectAndChart(document, closeItsNumbers: true));
        for (Stopwatch clock = Stopwatch.StartNew(); clock.Elapsed < ForExcel && Running().Any(program => program.StartsWith("EXCEL", StringComparison.Ordinal)); Thread.Sleep(500))
        {
        }

        Thread.Sleep(2000);
    }

    /// <summary>
    /// Both in one mail, which no test of the tier does: the Outlook of this measurement can crash as it ends
    /// (<see cref="OpenDraftDocument.PutIn"/>).
    /// </summary>
    private static void AddOfficeObjectAndChart(object document, bool closeItsNumbers)
    {
        OpenDraftDocument.PutIn(document, "Excel.Sheet.12");
        OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) =>
        {
            object chart = shapes.AddChart2(201, 51, at);
            if (closeItsNumbers)
            {
                CloseItsNumbers(chart);
            }

            return chart;
        });
    }

    /// <summary>
    /// Closes the sheet with a new chart's numbers, which Excel opens with it, as a person does who is done with it. Excel ends
    /// with its last sheet, at times before it has answered.
    /// </summary>
    private static void CloseItsNumbers(object shape)
    {
        object? chart = null;
        object? data = null;
        object? workbook = null;
        try
        {
            chart = ((dynamic)shape).Chart;
            data = ((dynamic)chart!).ChartData;
            ((dynamic)data!).Activate();
            workbook = ((dynamic)data).Workbook;
            ((dynamic)workbook!).Close();
        }
        catch (COMException ex) when (ItEnded.Contains(ex.HResult))
        {
        }
        finally
        {
            foreach (object? part in new[] { workbook, data, chart })
            {
                ComObjects.Release(part);
            }
        }
    }

    /// <summary>update_draft with a new text; the draft's id after it.</summary>
    private async Task<string> Updated(McpStdioClient server, string id, int i, int objectsKept)
    {
        (JsonElement answer, bool isError) = await server.CallToolWithIsErrorAsync(
            "update_draft", new { id, body = "Line one, round " + i.ToString(CultureInfo.InvariantCulture) + "\nLine two\nLine three", display = false });
        string updated = Recorded("update_draft", answer, isError);
        int kept = answer.TryGetProperty("objectsKept", out JsonElement list) && list.ValueKind == JsonValueKind.Array ? list.GetArrayLength() : 0;
        Assert.True(kept == objectsKept, "the update must keep " + objectsKept.ToString(CultureInfo.InvariantCulture) + " objects: " + answer.GetRawText());
        return updated;
    }

    private Task EditedInThePane(Q149OutlookClient client, ClaudeCliStandIn standIn, string store, string entryId, int i) =>
        WithTheWindow(client, store, entryId, window => EditInThePane(standIn, window, i));

    /// <summary>
    /// "Edit current draft" pressed in a draft's window, until the pane is done with it: these drafts have no signature and a
    /// test machine has one to give, so the choice of one ends the edit.
    /// </summary>
    private static void EditInThePane(ClaudeCliStandIn standIn, IntPtr window, int i)
    {
        standIn.AnswerBodiesWith("Line one, edited " + i.ToString(CultureInfo.InvariantCulture) + "\nLine two\nLine three");
        IntPtr edit = LivePaneTests.PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft");
        LivePaneTests.PaneControls.SetText(LivePaneTests.PaneControls.Find(window, "WindowsForms10.EDIT", null), "Make it shorter");
        LivePaneTests.PaneControls.Click(edit);
        string said = string.Empty;
        for (Stopwatch clock = Stopwatch.StartNew(); clock.Elapsed < InThePane; Thread.Sleep(200))
        {
            said = LivePaneTests.PaneControls.ReadStatus(window);
            if (said.Contains("The AI chose the signature", StringComparison.Ordinal) && LivePaneTests.PaneControls.IsEnabled(edit))
            {
                return;
            }
        }

        throw new TimeoutException("the pane did not finish its edit: \"" + said + "\"");
    }

    /// <summary>A saved draft of this run in its window, with the pane there, and the window closed without saving.</summary>
    private Task WithTheWindow(Q149OutlookClient client, string store, string entryId, Action<IntPtr> work)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        client.Run<object?>((app, ns) =>
        {
            WithItem((object)ns, entryId, store, item =>
            {
                Q149Drafts.RequireOwnUnsentDraft(Run, (dynamic)item);
                ((dynamic)item).Display(false);
            });
            return null;
        });
        try
        {
            IntPtr window = IntPtr.Zero;
            for (Stopwatch clock = Stopwatch.StartNew(); clock.Elapsed < InThePane; Thread.Sleep(200))
            {
                window = LiveOutlookTestMailer.ReadOpenDraft(Run.Hub, entryId, Run.Marker)?.Window ?? IntPtr.Zero;
                if (window != IntPtr.Zero && LivePaneTests.PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft") != IntPtr.Zero)
                {
                    break;
                }
            }

            Assert.True(window != IntPtr.Zero && LivePaneTests.PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft") != IntPtr.Zero,
                "the draft's window has no pane: this measurement runs with -WithAddIn");
            work(window);
        }
        finally
        {
            Assert.True(LiveOutlookTestMailer.CloseOpenDraftDiscarding(Run.Hub, entryId, Run.Marker), "the draft's window must be open to be closed");
        }

        return Task.CompletedTask;
    }

    /// <summary>One kind of round, Outlook read before the first and after each: the numbers themselves, and the growth a round over the last two thirds.</summary>
    private async Task Series(string leg, string name, int rounds, Func<int, Task> round)
    {
        int pid = OnlyOutlook();
        List<ProcessHandleReading> read = new() { Settled(pid) };
        Stopwatch clock = Stopwatch.StartNew();
        for (int i = 1; i <= rounds; i++)
        {
            await round(i);
            read.Add(Settled(pid));
        }

        long ms = clock.ElapsedMilliseconds;
        Q149Attempt line = new("S5-memory-" + leg, ++_step);
        line.Set("step", name).Set("rounds", rounds).Set("ms", ms)
            .Set("privateMB", read.Select(r => r.PrivateMegabytes).ToArray())
            .Set("handles", read.Select(r => r.Total).ToArray())
            .Set("gdi", read.Select(r => r.GdiObjects).ToArray())
            .Set("user", read.Select(r => r.UserObjects).ToArray())
            .Set("threads", read.Select(r => r.Threads).ToArray());
        Run.Write(line);
        Run.Log("MEMORY " + name + " x" + rounds.ToString(CultureInfo.InvariantCulture) + ": private " + Path(r => r.PrivateMegabytes, "0.0") + " MB, "
            + ARound(r => r.PrivateMegabytes * 1024, "0") + " KB a round; handles " + Path(r => r.Total, "0") + ", " + ARound(r => r.Total, "0.0")
            + " a round; GDI " + Path(r => r.GdiObjects, "0") + ", " + ARound(r => r.GdiObjects, "0.0") + " a round; USER " + Path(r => r.UserObjects, "0") + ", "
            + ARound(r => r.UserObjects, "0.0") + " a round; threads " + Path(r => r.Threads, "0") + "; "
            + (ms / rounds).ToString(CultureInfo.InvariantCulture) + " ms a round; " + Beside());

        string Path(Func<ProcessHandleReading, double> of, string format) =>
            string.Join(" > ", new[] { 0, rounds / 3, rounds * 2 / 3, rounds }.Select(n => of(read[n]).ToString(format, CultureInfo.InvariantCulture)));

        // The slope of the straight line that fits the readings best: one odd reading at an end does not decide it.
        string ARound(Func<ProcessHandleReading, double> of, string format)
        {
            int from = rounds / 3;
            double[] y = read.Skip(from).Select(of).ToArray();
            double middle = (y.Length - 1) / 2.0, mean = y.Average();
            double slope = y.Select((v, x) => (x - middle) * (v - mean)).Sum() / y.Select((_, x) => (x - middle) * (x - middle)).Sum();
            return slope.ToString("+" + format + ";-" + format + ";0", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>Outlook now against the first reading of the measurement.</summary>
    private void Whole(string leg, string name, ProcessHandleReading first, int pid)
    {
        ProcessHandleReading now = Settled(pid);
        Reading(leg, name, first, pid);
        Run.Log("MEMORY " + name + ": private " + first.PrivateMegabytes.ToString("0.0", CultureInfo.InvariantCulture) + " > " + now.PrivateMegabytes.ToString("0.0", CultureInfo.InvariantCulture)
            + " MB; handles " + first.Total.ToString(CultureInfo.InvariantCulture) + " > " + now.Total.ToString(CultureInfo.InvariantCulture) + "; " + Beside());
    }

    private static string Beside()
    {
        List<string> running = Running();
        return "beside it: " + (running.Count == 0 ? "no Office program" : string.Join(", ", running));
    }

    /// <summary>The Office programs that run beside Outlook, which an object in a draft starts, with the memory each has.</summary>
    private static List<string> Running()
    {
        List<string> running = new();
        foreach (string program in OfficePrograms)
        {
            foreach (Process process in Process.GetProcessesByName(program))
            {
                using (process)
                {
                    running.Add(program + " " + (process.PrivateMemorySize64 / 1048576).ToString(CultureInfo.InvariantCulture) + " MB");
                }
            }
        }

        return running;
    }
}
