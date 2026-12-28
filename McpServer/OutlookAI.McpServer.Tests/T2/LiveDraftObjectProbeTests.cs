using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What a picture, a table, an Office object, a chart and a floating drawing in a draft are to Word in Outlook's compose
/// window, and what is left of them after a rewrite, an undo, and a save as HTML mail (question 262). A measurement: it
/// writes what it found to the test's output, one line a reading, and a step Word refuses is a line too. It fails only
/// when the draft cannot be made or read, or when anything of its own is left behind.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftObjectProbeTests
{
    private const string Lines =
        "<p>Line one</p><p>Line two</p><table border=\"1\"><tr><td>Item</td><td>Cost</td></tr><tr><td>Rent</td><td>100</td></tr></table>"
        + "<p>Between</p><p>Last line</p>";

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftObjectProbeTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void WhatWordMakesOfTheObjectsInADraft_AndWhatIsLeftOfThem()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = Path.Combine(
            Path.GetDirectoryName(signature.FilePath)!, Path.GetFileNameWithoutExtension(signature.FilePath) + "_files", "sigimg.png");
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("objects-probe"),
            body: null, display: true, signature: signature.Name, bodyHtml: Lines);
        try
        {
            Step(draft, "as made", document => Describe(document, "a table from HTML"));
            Step(draft, "a picture", document =>
            {
                Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at));
                Describe(document, "a picture before line two");
            });
            Step(draft, "one undo after the product's write", document => MeasureUndo(document, record: false));
            Step(draft, "one undo after the product's write in an undo record", document => MeasureUndo(document, record: true));
            Step(draft, "one undo after the whole region is overwritten", MeasureUndoOfAnOverwrite);
            Step(draft, "a move without the clipboard", MeasureMove);
            Step(draft, "an Office object", document => AddOfficeObject(document));
            Step(draft, "a chart", document =>
            {
                Insert(document, 1, "inline", (shapes, at) => shapes.AddChart2(201, 51, at));
                Describe(document, "a chart before line one");
            });
            Step(draft, "the product's write around all of them", document =>
            {
                Write(document, "New first line\n[[picture:1]]\nNew last line");
                Describe(document, "after the write");
            });
            Step(draft, "a floating drawing", document =>
            {
                Insert(document, 1, "floating", (shapes, at) => shapes.AddPicture(picture, false, true, 10, 10, 20, 20, at));
                Describe(document, "a floating picture at line one");
                Write(document, "Refused?");
                Say("undo of the floating picture: " + Try(() => (bool)((dynamic)document).Undo(1)));
                Describe(document, "after that undo");
            });

            Assert.True(
                LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document => Describe(document, "as saved"), saveAndClose: true),
                "the draft's window must be open to save it");
            SayHtml("the saved mail", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId));

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(draft.EntryId, body: "Revised by update_draft " + Marker, display: false);
            Say($"update_draft: {updated.Status}, changed {string.Join("+", updated.Changed ?? Array.Empty<string>())}, "
                + $"images dropped {updated.InlineImagesDropped?.ToString(CultureInfo.InvariantCulture) ?? "none"}");
            SayHtml("the mail update_draft revised", LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, updated.EntryId));
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    // ------------------------------------------------------------------ the steps

    /// <summary>One step in the open window. A call Word refuses ends the step with a line, not the test.</summary>
    private void Step(DraftOutcome draft, string name, Action<object> work)
    {
        Say("== " + name);
        bool open = LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document =>
        {
            try
            {
                work(document);
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException or ArgumentException or InvalidCastException)
            {
                Say("   stopped: " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim());
            }
        });
        Assert.True(open, "no open window shows the draft at the step \"" + name + "\"");
    }

    private void MeasureUndo(object document, bool record)
    {
        string before = Look(document);
        object? application = null;
        object? undo = null;
        try
        {
            if (record)
            {
                application = ((dynamic)document).Application;
                undo = ((dynamic)application!).UndoRecord;
                ((dynamic)undo!).StartCustomRecord("OutlookAI probe");
                Say("recording: " + (bool)((dynamic)undo).IsRecordingCustomRecord);
            }

            Write(document, "New one\n[[picture:1]]\nNew two");
            if (record)
            {
                ((dynamic)undo!).EndCustomRecord();
                Say("still recording: " + (bool)((dynamic)undo).IsRecordingCustomRecord);
            }
        }
        finally
        {
            ComObjects.Release(undo);
            ComObjects.Release(application);
        }

        Describe(document, "written");
        UndoUntil(document, before);
    }

    private void MeasureUndoOfAnOverwrite(object document)
    {
        string before = Look(document);
        object? range = null;
        try
        {
            range = ((dynamic)document).Range(0, ComposeDocument.FindDraftEnd(document) - 1);
            ((dynamic)range!).Text = "Overwritten";
        }
        finally
        {
            ComObjects.Release(range);
        }

        Describe(document, "overwritten");
        UndoUntil(document, before);
    }

    /// <summary>How many single undo steps bring back the text and the objects, up to 40.</summary>
    private void UndoUntil(object document, string before)
    {
        for (int steps = 1; steps <= 40; steps++)
        {
            bool undone = (bool)((dynamic)document).Undo(1);
            string now = Look(document);
            if (steps == 1)
            {
                Say("after one undo: " + (now == before ? "everything is back" : "not everything is back: " + now));
            }

            if (now == before)
            {
                Say("everything back after " + steps + " undo step(s)");
                return;
            }

            if (!undone)
            {
                Say("nothing left to undo after " + steps + " step(s); before: " + before + "; now: " + now);
                return;
            }
        }

        Say("not back after 40 undo steps; before: " + before);
    }

    private void MeasureMove(object document)
    {
        string before = Look(document);
        uint clipboard = GetClipboardSequenceNumber();
        Insert(document, 1, "inline", (shapes, at) =>
        {
            object? shape = null;
            object? source = null;
            object? formatted = null;
            try
            {
                shape = shapes[1];
                source = ((dynamic)shape!).Range;
                formatted = ((dynamic)source!).FormattedText;
                ((dynamic)at).FormattedText = formatted;
            }
            finally
            {
                ComObjects.Release(formatted);
                ComObjects.Release(source);
                ComObjects.Release(shape);
            }

            return null;
        });
        Describe(document, "the picture copied to line one with FormattedText");
        Say("clipboard " + (GetClipboardSequenceNumber() == clipboard ? "untouched" : "CHANGED"));
        UndoUntil(document, before);
    }

    private void AddOfficeObject(object document)
    {
        foreach (string type in new[] { "Excel.Sheet.12", "Word.Document.12" })
        {
            string? failure = null;
            try
            {
                Insert(document, 2, "inline", (shapes, at) => shapes.AddOLEObject(
                    type, Type.Missing, false, false, Type.Missing, Type.Missing, Type.Missing, at));
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException)
            {
                failure = "0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim();
            }

            Say(type + ": " + (failure ?? "inserted"));
            if (failure == null)
            {
                Describe(document, "with an embedded " + type);
                return;
            }
        }
    }

    // ------------------------------------------------------------------ writing and reading

    private void Write(object document, string text)
    {
        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true,
            DraftWriteOptions.KeepEverything, out DraftWriteReport report);
        Say($"product write: inserted {inserted}, error {error ?? "none"}, kept {report.Kept.Count}, "
            + $"out of order {report.OutOfOrder.Count}, unknown tokens {report.UnknownTokens.Count}");
    }

    /// <summary>
    /// Runs <paramref name="insert"/> with the document's inline or floating shapes and a collapsed range at the start of
    /// paragraph <paramref name="paragraph"/>.
    /// </summary>
    private static void Insert(object document, int paragraph, string kind, Func<dynamic, object, object?> insert)
    {
        object? shapes = null;
        object? paragraphs = null;
        object? one = null;
        object? range = null;
        object? at = null;
        object? inserted = null;
        try
        {
            paragraphs = ((dynamic)document).Paragraphs;
            one = ((dynamic)paragraphs!).Item(paragraph);
            range = ((dynamic)one!).Range;
            int start = (int)((dynamic)range!).Start;
            at = ((dynamic)document).Range(start, start);
            shapes = kind == "floating" ? ((dynamic)document).Shapes : ((dynamic)document).InlineShapes;
            inserted = insert(shapes!, at!);
        }
        finally
        {
            ComObjects.Release(inserted);
            ComObjects.Release(shapes);
            ComObjects.Release(at);
            ComObjects.Release(range);
            ComObjects.Release(one);
            ComObjects.Release(paragraphs);
        }
    }

    /// <summary>The draft region as one line: its text and the count of what stands in it.</summary>
    private static string Look(object document)
    {
        int end = ComposeDocument.FindDraftEnd(document);
        object? region = null;
        object? shapes = null;
        object? tables = null;
        try
        {
            region = ((dynamic)document).Range(0, end);
            shapes = ((dynamic)region!).InlineShapes;
            tables = ((dynamic)region).Tables;
            return $"[0,{end}) shapes {(int)((dynamic)shapes!).Count} tables {(int)((dynamic)tables!).Count} text \""
                + Escaped((string?)((dynamic)region).Text ?? string.Empty) + "\"";
        }
        finally
        {
            ComObjects.Release(tables);
            ComObjects.Release(shapes);
            ComObjects.Release(region);
        }
    }

    private void Describe(object document, string what)
    {
        Say(what + ": " + Look(document));
        Say("   the product reads: \"" + Escaped(Try(() => ComposeDocument.ReadDraftText(document))) + "\"");
        object? shapes = null;
        object? fields = null;
        object? floating = null;
        try
        {
            shapes = ((dynamic)document).InlineShapes;
            int count = (int)((dynamic)shapes!).Count;
            for (int i = 1; i <= count; i++)
            {
                object? shape = null;
                object? range = null;
                try
                {
                    shape = ((dynamic)shapes)[i];
                    range = ((dynamic)shape!).Range;
                    Say($"   inline shape {i}: type {(int)((dynamic)shape).Type}, [{(int)((dynamic)range!).Start},{(int)((dynamic)range).End})");
                }
                finally
                {
                    ComObjects.Release(range);
                    ComObjects.Release(shape);
                }
            }

            fields = ((dynamic)document).Fields;
            Say("   fields: " + (int)((dynamic)fields!).Count);
            floating = ((dynamic)document).Shapes;
            Say("   floating shapes: " + (int)((dynamic)floating!).Count);
        }
        finally
        {
            ComObjects.Release(floating);
            ComObjects.Release(fields);
            ComObjects.Release(shapes);
        }
    }

    private void SayHtml(string what, string html)
    {
        int Count(string sought)
        {
            int count = 0;
            for (int at = html.IndexOf(sought, StringComparison.OrdinalIgnoreCase); at >= 0;
                at = html.IndexOf(sought, at + sought.Length, StringComparison.OrdinalIgnoreCase))
            {
                count++;
            }

            return count;
        }

        Say($"{what}: {html.Length} characters, <img {Count("<img")}, cid: {Count("src=\"cid:")}, <table {Count("<table")}, "
            + $"<o:OLEObject {Count("<o:OLEObject")}, <v:shape {Count("<v:shape ")}, <v:rect {Count("<v:rect")}, "
            + $"Rent {Count("Rent")}, New first line {Count("New first line")}, Revised {Count("Revised by update_draft")}");
    }

    private static string Try<T>(Func<T> read)
    {
        try
        {
            return Convert.ToString(read(), CultureInfo.InvariantCulture) ?? string.Empty;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            return "(refused: 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim() + ")";
        }
    }

    private static string Escaped(string text)
    {
        StringBuilder shown = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            _ = c < ' ' ? shown.Append("\\x").Append(((int)c).ToString("X2", CultureInfo.InvariantCulture)) : shown.Append(c);
        }

        return shown.ToString();
    }

    private void Say(string line) => _output.WriteLine("PROBE " + line);

    [DllImport("user32.dll")]
    private static extern uint GetClipboardSequenceNumber();
}
