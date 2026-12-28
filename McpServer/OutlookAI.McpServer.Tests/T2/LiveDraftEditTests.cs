using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// An AI edit of a draft in Outlook's own compose window (question 262): what a person put in the draft stays, one Ctrl+Z
/// brings back all of it, an edit of the selection touches nothing else, an edit that fails halfway is taken back, and
/// <c>update_draft</c> takes out only what it put in itself or what it is told to. Each reading goes to the output as well.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftEditTests
{
    private const string Drafted =
        "<p>Line one</p><p>Line two</p><table border=\"1\"><tr><td>Item</td><td>Cost</td></tr><tr><td>Rent</td><td>100</td></tr></table>"
        + "<p>Between</p><p>Last line</p>";

    private const string OwnTable = "<p>Body</p><table border=\"1\"><tr><td>Own</td><td>7</td></tr></table>";

    private const ushort ControlKey = 0x11;
    private const ushort ZKey = 0x5A;

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _wrong = new();

    public LiveDraftEditTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AnEditInTheComposeWindow_KeepsWhatIsInTheDraft_AndOneCtrlZBringsAllOfItBack()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = PictureOf(signature);
        WithDraft("edit", signature.Name, Drafted, draft =>
        {
            In(draft, document => OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at)));

            // The key a person presses, not the call: which of the window's undo lists it works on is Outlook's to say.
            string before = string.Empty;
            In(draft, document =>
            {
                before = OpenDraftDocument.Whole(document);
                Say("before: " + before);
                DraftWriteReport report = Write(document, "New first\n[[picture:1]]\nNew last");
                Check(report.Kept.Count == 2, "the picture and the table stay: " + string.Join(" ", report.Kept));
                string after = OpenDraftDocument.Whole(document);
                Say("after:  " + after);
                Check(after.Contains("New first", StringComparison.Ordinal) && !after.Contains("Line one", StringComparison.Ordinal), "the new text is in place of the old");
            });
            PressCtrlZ(draft, before, "a rewrite of the draft");

            // A signature the pane puts in, pictures embedded, is a step of its own.
            In(draft, document =>
            {
                (bool applied, string? error) = ComposeDocument.ApplySignatureAsOneStep(document, signature.FilePath, out bool partly);
                Check(applied && !partly, "the signature goes in over itself: " + (error ?? "no error"));
                Say("the signature in again: " + OpenDraftDocument.Whole(document));
                Check((bool)((dynamic)document).Undo(1), "one undo step");
                Same(before, document, "one undo takes the signature's change back");
            });

            // An Office object and a chart. In the first seconds after one went in, Word answers an undo with "nothing to
            // undo" (2026-12-28; LiveDraftObjectProbeTests measures how long), so the edit comes a while later, as a person's.
            foreach (string kind in new[] { "Excel.Sheet.12", "chart" })
            {
                In(draft, document => OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => kind == "chart"
                    ? shapes.AddChart2(201, 51, at)
                    : shapes.AddOLEObject(kind, Type.Missing, false, false, Type.Missing, Type.Missing, Type.Missing, at)));
                Thread.Sleep(20_000);
                In(draft, document =>
                {
                    before = OpenDraftDocument.Whole(document);
                    Say("with " + kind + ": " + before);
                    DraftWriteReport report = Write(document, "Newer first\nNewer last");
                    Say("kept: " + string.Join(" ", report.Kept));
                });
                PressCtrlZ(draft, before, "a rewrite with " + kind + " in the draft");
            }
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AnEditThatFailsHalfway_IsTakenBack()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = PictureOf(signature);
        WithDraft("halfway", signature.Name, Drafted, draft => In(draft, document =>
        {
            OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at));
            (int start, int end) = OpenDraftDocument.Find(document, "Line one");
            string locked = OpenDraftDocument.Try(() => Lock(document, start, end));
            Say("a part of the first line locked against changes: " + locked);
            string before = OpenDraftDocument.Whole(document);
            Say("before: " + before);

            // Written back to front: the last paragraphs are new by the time the locked first line refuses.
            (bool inserted, string? error) = ComposeDocument.WriteDraftText(
                document, "New first\n[[picture:1]]\nNew last", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true,
                DraftWriteOptions.KeepEverything, out DraftWriteReport report);
            Say($"the write: inserted {inserted}, partly changed {report.PartlyChanged}, error {error ?? "none"}");
            Say("after:  " + OpenDraftDocument.Whole(document));
            if (inserted)
            {
                Say("PROVED NOTHING about a write that fails: Word wrote over the locked part.");
                return;
            }

            Check(!report.PartlyChanged, "the failed write says it is taken back");
            Same(before, document, "the failed write left the draft as it was");
        }));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AnEditOfTheSelection_TouchesNothingElse()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = PictureOf(signature);
        WithDraft("selection", signature.Name, Drafted, draft =>
        {
            In(draft, document => OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at)));

            // Word has one selection, the last window's: with another compose window on top it is not taken for this draft's.
            WithDraft("selection-other", "none", "<p>Another draft</p>", other =>
            {
                In(draft, document => SelectText(document, "two"));
                In(other, document => SelectText(document, "Another"));
                In(draft, document => Refused(document, "text in another window", DraftSelection.AnotherWindow));
            });

            In(draft, document =>
            {
                string before = OpenDraftDocument.Whole(document);

                // Words in the middle of a paragraph, with the spaces around them.
                (int start, int end) = OpenDraftDocument.Find(document, "ne two");
                OpenDraftDocument.Select(document, start + 2, end);
                Replace(document, "two", " 2 ");
                Expect(document, before.Replace("Line two", "Line 2", StringComparison.Ordinal), "words in a paragraph");
                Undo(document, before, "the edit of the selected words");

                // Whole paragraphs with their marks and the picture between them, two paragraphs for one.
                (start, _) = OpenDraftDocument.Find(document, "Line one");
                (_, end) = OpenDraftDocument.Find(document, "Line two");
                OpenDraftDocument.Select(document, start, end + 1);
                Replace(document, "Line one\r[[picture:1]]Line two", "First\nSecond\n[[picture:1]] seen");
                Say("two paragraphs and the picture: " + OpenDraftDocument.Whole(document));
                Check(OpenDraftDocument.Whole(document).Contains("text \"First\\x0DSecond\\x0D/ seen\\x0DItem", StringComparison.Ordinal), "the paragraphs around the picture");
                Undo(document, before, "the edit around the picture");

                // One cell, and more than one.
                SelectText(document, "Rent");
                Replace(document, "Rent", "Hire");
                Expect(document, before.Replace("Rent", "Hire", StringComparison.Ordinal), "a cell");
                Undo(document, before, "the edit in a cell");
                (start, _) = OpenDraftDocument.Find(document, "Rent");
                (_, end) = OpenDraftDocument.Find(document, "100");
                OpenDraftDocument.Select(document, start, end);
                Refused(document, "two cells", DraftSelection.AcrossCells);

                // The signature, and everything at once: then the draft's part.
                (start, end) = OpenDraftDocument.Find(document, signature.BodyMarker);
                OpenDraftDocument.Select(document, start, end);
                Refused(document, "the signature", DraftSelection.OutsideTheDraft);
                OpenDraftDocument.Select(document, 0, ComposeDocument.GetDocumentEnd(document));
                Replace(document, null, "All\n[[picture:1]]\nof it");
                Say("everything selected: " + OpenDraftDocument.Whole(document));
                Check(OpenDraftDocument.Whole(document).Contains(signature.BodyMarker, StringComparison.Ordinal), "the signature stays");
                Undo(document, before, "the edit of everything selected");

                OpenDraftDocument.Select(document, start, start);
                Refused(document, "a cursor", null);
            });
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_TakesOutItsOwnTableAndWhatItIsTold_AndNothingElse()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = PictureOf(signature);
        WithDraft("update", signature.Name, OwnTable, draft =>
        {
            In(
                draft,
                document =>
                {
                    AddTable(document, "Person", "1");
                    OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at));
                    Say("the server's table, and a person's table and picture: " + OpenDraftDocument.Whole(document));
                },
                saveAndClose: true);

            string id = draft.EntryId;
            UpdateDraftOutcome second = Update(ref id, "body_html again", html: "<p>Second body</p><table><tr><td>Own</td><td>8</td></tr></table>");
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(Kept(second, "[[picture:", "holding: Person | 1"), "body_html leaves a person's table and picture");
            Check(Cells(html, "Person") == 1 && Cells(html, "7") == 0 && Cells(html, "8") == 1, "and replaces its own table");

            UpdateDraftOutcome third = Update(ref id, "a plain body", text: "Third body");
            html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(Kept(third, "[[picture:", "holding: Person | 1") && Cells(html, "8") == 0, "body replaces the table body_html brought");

            string table = third.ObjectsKept!.Single(k => k.StartsWith("[[table:", StringComparison.Ordinal));
            DraftRefusedException refused = Assert.Throws<DraftRefusedException>(
                () => Service.UpdateDraft(id, removeObjects: new[] { table.Replace("Person", "Nobody", StringComparison.Ordinal) }, display: false));
            Say("a marker that no longer fits: " + refused.Message);
            Check(refused.Message.StartsWith("THIS CALL CHANGED NOTHING", StringComparison.Ordinal), "it changes nothing and says so");

            UpdateDraftOutcome fourth = Update(ref id, "the person's table named", remove: new[] { table });
            html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(fourth.ObjectsRemoved?.Count == 1 && Cells(html, "Person") == 0, "the named table goes");

            // Word breaks its lines of HTML at any space.
            Check(Regex.IsMatch(html, @"Third\s+body"), "and the text stays: " + OpenDraftDocument.Escaped(html[Math.Max(0, html.Length - 2500)..]));
            Check(fourth.InlineImagesDropped == null && Kept(fourth, "[[picture:"), "and so does the picture");
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_OfAMailWithAnOfficeObjectAndAChart_KeepsThem()
    {
        WithDraft("objects", "none", "<p>Line one</p><p>Line two</p>", draft =>
        {
            foreach (string kind in new[] { "Excel.Sheet.12", "chart" })
            {
                In(draft, document => Say(kind + ": " + OpenDraftDocument.Try(() =>
                {
                    OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => kind == "chart"
                        ? shapes.AddChart2(201, 51, at)
                        : shapes.AddOLEObject(kind, Type.Missing, false, false, Type.Missing, Type.Missing, Type.Missing, at));
                    return "inserted";
                })));
            }

            In(draft, document => Say("as saved: " + OpenDraftDocument.Whole(document) + " read as " + ComposeDocument.ReadDraftText(document)), saveAndClose: true);
            string id = draft.EntryId;
            Say("the saved mail: " + LiveDraftObjectProbeTests.CountHtml(LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id)));
            UpdateDraftOutcome updated = Update(ref id, "a plain body", text: "New body");
            Say("the revised mail: " + LiveDraftObjectProbeTests.CountHtml(LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id)));
            Check(updated.ObjectsKept?.Count == 2, "both are still in the draft: " + string.Join(" ", updated.ObjectsKept ?? Array.Empty<string>()));
        });
    }

    // ------------------------------------------------------------------ the drafts and their window

    private void WithDraft(string label, string signature, string html, Action<DraftOutcome> work)
    {
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-" + label),
            body: null, display: true, signature: signature, bodyHtml: html);
        bool outermost = _depth++ == 0;
        try
        {
            work(draft);
        }
        finally
        {
            _depth--;
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            if (outermost)
            {
                LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            }
        }

        if (outermost)
        {
            Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
            Assert.True(_wrong.Count == 0, "not as it should be:\n" + string.Join("\n", _wrong));
        }
    }

    private int _depth;

    private void In(DraftOutcome draft, Action<object> work, bool saveAndClose = false)
    {
        Assert.True(
            LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document =>
            {
                try
                {
                    work(document);
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException or ArgumentException or InvalidCastException)
                {
                    _wrong.Add("Outlook refused a step: 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim()
                        + " at " + (ex.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains(nameof(LiveDraftEditTests), StringComparison.Ordinal))?.Trim() ?? "?"));
                }
            }, saveAndClose),
            "no open window shows the draft");
    }

    /// <summary>Presses Ctrl+Z in the draft's window, its text having the keyboard, and waits for <paramref name="before"/>.</summary>
    private void PressCtrlZ(DraftOutcome draft, string before, string after)
    {
        OpenDraftReading? open = LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker);
        Assert.NotNull(open);
        TestWin32.TakeForeground(open!.Window);
        Thread.Sleep(500);
        if (TestWin32.GetForegroundWindow() != open.Window || !TestInput.Press(ControlKey, ZKey))
        {
            _wrong.Add("the draft's window did not get the keyboard, so Ctrl+Z was not pressed after " + after);
            return;
        }

        string now = string.Empty;
        for (int i = 0; i < 20 && now != before; i++)
        {
            Thread.Sleep(500);
            In(draft, document => now = OpenDraftDocument.Whole(document));
        }

        Say("Ctrl+Z after " + after + ": " + (now == before ? "everything is back" : "NOT everything is back: " + now));
        Check(now == before, "one Ctrl+Z brings the draft back after " + after);
        if (now != before)
        {
            In(draft, document => Say("one more undo by the call: " + (bool)((dynamic)document).Undo(1) + " " + OpenDraftDocument.Whole(document)));
        }
    }

    // ------------------------------------------------------------------ the steps in a window

    private DraftWriteReport Write(object document, string text)
    {
        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true, DraftWriteOptions.KeepEverything,
            out DraftWriteReport report);
        Check(inserted, "the write goes through: " + (error ?? "no error"));
        return report;
    }

    private void Replace(object document, string? selected, string text)
    {
        using DraftSelection? selection = DraftSelection.Take(document, out string? refusal);
        Say("selected: " + OpenDraftDocument.Escaped(selection?.Text ?? "refused: " + refusal));
        if (selection == null)
        {
            Check(false, "a selection is read: " + refusal);
            return;
        }

        Check(selected == null || selection.Text == selected, "the selection reads \"" + OpenDraftDocument.Escaped(selected ?? string.Empty) + "\"");
        (bool written, string? error) = selection.Replace(document, text, DraftWriteOptions.KeepEverything, out _);
        Check(written, "the edit of the selection goes through: " + (error ?? "no error"));
    }

    private void Refused(object document, string what, string? why)
    {
        using DraftSelection? selection = DraftSelection.Take(document, out string? refusal);
        Say(what + " selected: " + (refusal ?? "taken as " + OpenDraftDocument.Escaped(selection!.Text)));
        Check(selection == null && (why == null || refusal == why), what + " cannot be edited");
    }

    private void Undo(object document, string before, string what)
    {
        Check((bool)((dynamic)document).Undo(1), "something to undo after " + what);
        Same(before, document, "one undo takes back " + what);
    }

    private void Same(string before, object document, string what)
    {
        string now = OpenDraftDocument.Whole(document);
        Say(what + ": " + (now == before ? "yes" : "NO: " + now));
        Check(now == before, what);
    }

    /// <summary>What the document holds, apart from the count of characters before the signature.</summary>
    private void Expect(object document, string expected, string what)
    {
        string Text(string whole) => whole[whole.IndexOf(" signature ", StringComparison.Ordinal)..];
        string now = OpenDraftDocument.Whole(document);
        Say(what + ": " + now);
        Check(Text(now) == Text(expected), what + ": nothing but the selection changed");
    }

    private static void SelectText(object document, string text)
    {
        (int start, int end) = OpenDraftDocument.Find(document, text);
        OpenDraftDocument.Select(document, start, end);
    }

    /// <summary>Locks <c>[start, end)</c> in a content control, which Word then refuses to change.</summary>
    private static string Lock(object document, int start, int end)
    {
        object? controls = null;
        object? range = null;
        object? control = null;
        try
        {
            controls = ((dynamic)document).ContentControls;
            range = ((dynamic)document).Range(start, end);
            control = ((dynamic)controls!).Add(0, range); // wdContentControlRichText
            ((dynamic)control!).LockContents = true;
            ((dynamic)control).LockContentControl = true;
            return "yes";
        }
        finally
        {
            ComObjects.Release(control);
            ComObjects.Release(range);
            ComObjects.Release(controls);
        }
    }

    /// <summary>A table of one row in a paragraph of its own at the end of the draft region, as a person's Insert Table makes one.</summary>
    private static void AddTable(object document, string first, string second)
    {
        object? at = null;
        object? tables = null;
        object? table = null;
        try
        {
            int end = ComposeDocument.FindDraftEnd(document) - 1;
            at = ((dynamic)document).Range(end, end);
            ((dynamic)at!).InsertBefore("\r");
            tables = ((dynamic)document).Tables;
            table = ((dynamic)tables!).Add(at, 1, 2);
            for (int i = 1; i <= 2; i++)
            {
                object? cell = null;
                object? range = null;
                try
                {
                    cell = ((dynamic)table!).Cell(1, i);
                    range = ((dynamic)cell!).Range;
                    ((dynamic)range!).Text = i == 1 ? first : second;
                }
                finally
                {
                    ComObjects.Release(range);
                    ComObjects.Release(cell);
                }
            }
        }
        finally
        {
            ComObjects.Release(table);
            ComObjects.Release(tables);
            ComObjects.Release(at);
        }
    }

    private UpdateDraftOutcome Update(ref string id, string what, string? text = null, string? html = null, string[]? remove = null)
    {
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
        UpdateDraftOutcome updated = Service.UpdateDraft(id, body: text, bodyHtml: html, removeObjects: remove, display: false);
        id = updated.EntryId;
        Say($"update_draft with {what}: changed {string.Join("+", updated.Changed ?? Array.Empty<string>())}, "
            + $"kept {string.Join(" ", updated.ObjectsKept ?? Array.Empty<string>())}, removed {string.Join(" ", updated.ObjectsRemoved ?? Array.Empty<string>())}, "
            + $"images dropped {updated.InlineImagesDropped?.ToString(CultureInfo.InvariantCulture) ?? "none"}");
        return updated;
    }

    private static bool Kept(UpdateDraftOutcome updated, params string[] holding) =>
        updated.ObjectsKept?.Count == holding.Length && holding.All(h => updated.ObjectsKept.Any(k => k.Contains(h, StringComparison.Ordinal)));

    /// <summary>How many table cells of the HTML hold exactly <paramref name="text"/>.</summary>
    private static int Cells(string html, string text) =>
        System.Text.RegularExpressions.Regex.Matches(html, "<td.*?</td>", System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            .Count(cell => HtmlToText.Convert(cell.Value).Trim() == text);

    private static string PictureOf(TestSignature signature) => Path.Combine(
        Path.GetDirectoryName(signature.FilePath)!, Path.GetFileNameWithoutExtension(signature.FilePath) + "_files", "sigimg.png");

    private void Check(bool right, string what)
    {
        if (!right)
        {
            _wrong.Add(what);
            Say("WRONG: " + what);
        }
    }

    private void Say(string line) => _output.WriteLine("EDIT " + line);
}
