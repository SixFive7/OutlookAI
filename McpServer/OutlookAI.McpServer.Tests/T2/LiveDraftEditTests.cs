// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
    [Trait("Requires", "LocalSignatures")]
    public void AnEditInTheComposeWindow_KeepsWhatIsInTheDraft_AndOneCtrlZBringsAllOfItBack()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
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
        });
    }

    /// <summary>
    /// The same with an Office object or a chart in the draft. In the first seconds after one went in, Word answers an undo with
    /// "nothing to undo" (2026-12-28), so the edit comes a while later, as a person's.
    /// </summary>
    [Theory]
    [InlineData("Excel.Sheet.12")]
    [InlineData("chart")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnEditOfADraftWithAnOfficeObjectOrAChart_KeepsIt_AndOneCtrlZBringsAllOfItBack(string kind)
    {
        using TestSignature signature = TestSignature.Create(Marker);
        WithDraft("edit-" + kind, signature.Name, Drafted, draft =>
        {
            In(draft, document => OpenDraftDocument.PutIn(document, kind));
            Thread.Sleep(20_000);
            string before = string.Empty;
            In(draft, document =>
            {
                before = OpenDraftDocument.Whole(document);
                Say("with " + kind + ": " + before);
                DraftWriteReport report = Write(document, "Newer first\nNewer last");
                Check(report.Kept.Count == 2, "it and the table stay: " + string.Join(" ", report.Kept));
            });
            PressCtrlZ(draft, before, "a rewrite with " + kind + " in the draft");
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnEditThatFailsHalfway_IsTakenBack()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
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
    [Trait("Requires", "LocalSignatures")]
    public void AnEditOfTheSelection_TouchesNothingElse()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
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
                Replace(document, "Line one\n[[picture:1]]Line two", "First\nSecond\n[[picture:1]] seen");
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
    [Trait("Requires", "LocalSignatures")]
    public void TextAboveATableTheDraftStartsWith_GoesAboveIt_AndSoItDoesInASelection()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        WithDraft("top", signature.Name, Drafted, draft => In(draft, document =>
        {
            Delete(document, 0, OpenDraftDocument.Find(document, "Item").Start);
            string before = OpenDraftDocument.Whole(document);
            Say("a table at the top: " + before);
            DraftWriteReport report = Write(document, "Above\n[[table:1]]\nBelow");
            string after = OpenDraftDocument.Whole(document);
            Say("text above and below it: " + after);
            Check(report.OutOfOrder.Count == 0 && after.Contains("text \"Above\\x0DItem", StringComparison.Ordinal), "the text goes above the table");

            // The table and the line below it selected, with a line of the draft above them.
            OpenDraftDocument.Select(document, OpenDraftDocument.Find(document, "Item").Start, OpenDraftDocument.Find(document, "Below").End);
            Replace(document, null, "Between\n[[table:1]]\nLast");
            string selected = OpenDraftDocument.Whole(document);
            Say("the same in a selection: " + selected);
            Check(selected.Contains("Above\\x0DBetween\\x0DItem", StringComparison.Ordinal) && selected.Contains("Last", StringComparison.Ordinal),
                "the text of a selection goes above its table");
            Undo(document, after, "the edit of the selection");
            Undo(document, before, "the edit of the draft");
        }));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnEquation_StaysOneThing_AndGoesWhenItIsNamed()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        WithDraft("equation", signature.Name, "<p>Line one</p><p>Line two here</p><p>Last line</p>", draft =>
        {
            In(
                draft,
                document =>
                {
                    Say("an equation put in: " + OpenDraftDocument.Try(() => AddEquation(document, "two", "a=b+c")));
                    string before = Whole(document);
                    string read = ComposeDocument.ReadDraftText(document);
                    Say("before: " + before + " read as " + OpenDraftDocument.Escaped(read));
                    Check(Regex.IsMatch(read, @"Line \[\[equation:1 holding: [^\]]+\]\] here"), "the AI reads the equation as a marker");
                    string equation = Equations(document);

                    DraftWriteReport report = Write(document, "New first\nNew [[equation:1]] text");
                    Say("the text around it written: " + Whole(document) + " kept " + string.Join(" ", report.Kept));
                    Check(Equations(document) == equation, "the equation is as it was, and the new text is not part of it");
                    UndoTo(document, before, "the edit around the equation");

                    DraftAnswer answer = DraftAnswer.Read("[[remove equation:1]]\nAll new", read, request: null);
                    (bool written, string? error) = ComposeDocument.WriteDraftText(
                        document, answer.Text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true, answer.Options, out report);
                    Say("the equation named: " + Whole(document));
                    Check(written && report.Removed.Count == 1 && Equations(document).StartsWith("0 ", StringComparison.Ordinal), "the named equation goes: " + (error ?? "no error"));
                    UndoTo(document, before, "the edit that took the equation out");
                },
                saveAndClose: true);

            string id = draft.EntryId;
            UpdateDraftOutcome updated = Update(ref id, "a plain body in a mail that was saved with an equation", text: "New body");
            Check(updated.ObjectsKept?.Count == 1, "the saved equation is still in the draft, as whatever Outlook reads it: " + string.Join(" ", updated.ObjectsKept ?? Array.Empty<string>()));
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ARefusedUpdate_LeavesTheOpenWindowAndWhatWasTypedInIt()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        WithDraft("open", "none", Drafted, draft =>
        {
            string before = string.Empty;
            In(draft, document =>
            {
                TypeAt(document, OpenDraftDocument.Find(document, "Line two").End, " typed since");
                before = OpenDraftDocument.Whole(document);
                Say("the draft in its window, with text that was never saved: " + before);
            });

            // A signature in the same call would go in before the body.
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            DraftRefusedException refused = Assert.Throws<DraftRefusedException>(() => Service.UpdateDraft(
                draft.EntryId, body: "New", signature: signature.Name, removeObjects: new[] { "table:9" }, display: false));
            Say("refused: " + refused.Message);
            In(draft, document => Same(before, document, "the refused call left the open window as it was"));

            string id = draft.EntryId;
            _ = Update(ref id, "the table named", remove: new[] { "table:1" });
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(Cells(html, "Rent") == 0 && Shows(html, "typed since"), "the next call works on what the window showed: " + End(html));
        });
    }

    /// <summary>
    /// <c>update_draft</c> on a draft somebody has open (question 223) that holds a table and a picture of theirs: the text goes
    /// round them in that window, a signature comes in the same step, one undo brings all of it back, and the saved draft has
    /// what the window shows.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnUpdateInTheOpenWindow_WritesAroundWhatStandsThere_AsOneUndoStep()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
        WithDraft("window", "none", "<p>Line one</p><p>Line two</p>", draft =>
        {
            string before = string.Empty;
            string read = string.Empty;
            In(draft, document =>
            {
                AddTable(document, "Person", "1");
                OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at));
                before = OpenDraftDocument.Whole(document);
                read = ComposeDocument.ReadDraftText(document);
                Say("a person's table and picture in the open window: " + before + " read as " + OpenDraftDocument.Escaped(read));
            });

            string id = draft.EntryId;
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(id, body: "New first\nNew second", signature: signature.Name, display: false);
            Say("updated: kept " + string.Join(" ", updated.ObjectsKept ?? Array.Empty<string>()) + ", displayed " + updated.Displayed);
            Check(Kept(updated, "[[picture:", "holding: Person | 1") && updated.Displayed, "the table and the picture stay, and so does the window");

            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(Cells(html, "Person") == 1 && Shows(html, "New second") && !Shows(html, "Line two"), "the saved draft has the new text and the table: " + End(html));
            In(draft, document =>
            {
                Say("the window after it: " + OpenDraftDocument.Whole(document));
                Check(ComposeDocument.ReadSignatureText(document).Length > 0, "the window shows the signature");
                Undo(document, before, "the whole update");
            });
        });
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void UpdateDraft_TakesOutItsOwnTableAndWhatItIsTold_AndNothingElse()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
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
            Check(refused.Message.StartsWith("NOTHING OF THIS CALL WAS SAVED", StringComparison.Ordinal), "it changes nothing and says so");

            UpdateDraftOutcome fourth = Update(ref id, "the person's table named", remove: new[] { table });
            html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(fourth.ObjectsRemoved?.Count == 1 && Cells(html, "Person") == 0, "the named table goes");

            Check(Shows(html, "Third body"), "and the text stays: " + End(html));
            Check(fourth.InlineImagesDropped == null && Kept(fourth, "[[picture:"), "and so does the picture");

            // No new body: the server's own table is part of the text that stays then.
            UpdateDraftOutcome fifth = Update(ref id, "body_html with a table", html: OwnTable);
            UpdateDraftOutcome sixth = Update(ref id, "the picture named", remove: new[] { fifth.ObjectsKept!.Single() });
            html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
            Check(sixth.ObjectsRemoved?.Count == 1 && Kept(sixth, "holding: Own | 7") && Cells(html, "7") == 1, "the picture goes and the server's table stays");
        });
    }

    /// <summary>
    /// A drawing and a text box that float beside the text: a rewrite writes around the place each has in it, taking one out
    /// is one undo step like any other, and both are still that in the saved mail.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AFloatingDrawing_StaysWithItsLine_AndGoesWhenItIsNamed()
    {
        WithDraft("floating", "none", "<p>Line one</p><p>Line two</p><p>Line three</p>", draft =>
        {
            string first = string.Empty;
            In(draft, document =>
            {
                OpenDraftDocument.Insert(document, 3, "floating", (shapes, at) => shapes.AddTextbox(1, 10, 10, 80, 30, at));
                OpenDraftDocument.Insert(document, 2, "floating", (shapes, at) => shapes.AddShape(33, 10, 10, 60, 30, at));
            });
            In(draft, document =>
            {
                string before = OpenDraftDocument.Whole(document);
                string read = ComposeDocument.ReadDraftText(document);
                Say("before: " + before + " read as " + OpenDraftDocument.Escaped(read));
                Check(Regex.IsMatch(read, @"^Line one\s+\[\[drawing:1 \d+x\d+\]\]Line two\s+\[\[drawing:2 \d+x\d+\]\]Line three\s*$"), "each is read at the start of its line");
                first = Regex.Match(read, @"\[\[drawing:1[^\]]*\]\]").Value;

                DraftWriteReport report = Write(document, "New one\nAnd another\n[[drawing:1]]Line two, longer\n[[drawing:2]]New three");
                Say("after:  " + OpenDraftDocument.Whole(document));
                Check(report.Kept.Count == 2 && Beside(document).SequenceEqual(new[] { "Line two, longer", "New three" }), "both stay with their lines");
                Undo(document, before, "a rewrite around both");

                report = Write(document, "New one\nNew two");
                Say("after:  " + OpenDraftDocument.Whole(document));
                Check(report.Kept.Count == 2 && Beside(document).Count == 2, "a text that names neither leaves both");
                Undo(document, before, "a text that names neither");

                (bool inserted, string? error) = ComposeDocument.WriteDraftText(
                    document, "New one\nNew two\n[[drawing:2]]Line three", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true,
                    new DraftWriteOptions(new[] { first }, Array.Empty<string>()), out report);
                Say("after:  " + OpenDraftDocument.Whole(document));
                Check(inserted && report.Removed.Count == 1 && Beside(document).SequenceEqual(new[] { "Line three" }), "the one named goes: " + (error ?? "no error"));
                Undo(document, before, "one taken out");
            });

            In(draft, _ => { }, saveAndClose: true);
            string id = draft.EntryId;
            SayFloating(id, "as saved");
            UpdateDraftOutcome plain = Update(ref id, "a plain body", text: "New body");
            Check(Kept(plain, "[[drawing:1", "[[drawing:2"), "both are kept in the saved mail");
            SayFloating(id, "after the update");
            if (plain.ObjectsKept is not { Count: > 0 })
            {
                return;
            }

            // Both hang on the one line of the new body now, and Word stores the drawings of one line in an order of its own.
            string size = Regex.Match(plain.ObjectsKept[0], @"\d+x\d+").Value;
            UpdateDraftOutcome second = Update(ref id, "a new body and one of them named", text: "Newer body", remove: new[] { plain.ObjectsKept[0] });
            Check(
                second.ObjectsRemoved?.Count == 1 && second.ObjectsRemoved[0].Contains(size, StringComparison.Ordinal)
                    && Kept(second, "[[drawing:") && !second.ObjectsKept![0].Contains(size, StringComparison.Ordinal),
                "the one named goes from the saved mail and the other stays");
        });
    }

    /// <summary>
    /// A picture that floats: an update of the saved draft cannot tell that it is one, an update in the draft's open window can.
    /// The name that the first gives it is the name the second takes it out by.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AFloatingPicture_GoesByTheNameItHadUnseen_AlsoInItsWindow()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        string picture = signature.PicturePath;
        WithDraft("floating-picture", "none", "<p>Line one</p><p>Line two</p>", draft =>
        {
            In(
                draft,
                document =>
                {
                    OpenDraftDocument.Insert(document, 2, "floating", (shapes, at) => shapes.AddPicture(picture, false, true, 10, 10, 60, 30, at));
                    Say("before: " + OpenDraftDocument.Whole(document) + " read as " + OpenDraftDocument.Escaped(ComposeDocument.ReadDraftText(document)));
                },
                saveAndClose: true);

            string id = draft.EntryId;
            UpdateDraftOutcome unseen = Update(ref id, "a plain body", text: "New body");
            Check(unseen.ObjectsKept?.Count == 1, "the picture stays");
            DraftOutcome opened = new() { EntryId = Service.OpenInOutlook(id).EntryId };
            In(opened, document => Say("in its window: " + OpenDraftDocument.Whole(document) + " read as " + OpenDraftDocument.Escaped(ComposeDocument.ReadDraftText(document))));
            UpdateDraftOutcome seen = Update(ref id, "its name, in the open window", text: "Newer body", remove: unseen.ObjectsKept?.ToArray());
            Check(seen.Displayed && seen.ObjectsRemoved?.Count == 1 && seen.ObjectsKept == null, "the name takes it out in the window");
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, id, Marker);
        });
    }

    /// <summary>
    /// What the saved mail's HTML holds of its drawings, and what Outlook makes of them in a window that opens it again.
    /// </summary>
    private void SayFloating(string id, string when)
    {
        string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);
        Say(when + ", in the HTML: " + string.Join(" ", Regex.Matches(html, @"<(v:|img|w:wrap|!--\[if|!\[if|!\[endif|o:p|p|span)[^>]*>").Select(m => OpenDraftDocument.Escaped(m.Value))));
        DraftOutcome opened = new() { EntryId = Service.OpenInOutlook(id).EntryId };
        In(opened, document =>
        {
            Say(when + ", opened again: " + OpenDraftDocument.Whole(document) + " read as " + OpenDraftDocument.Escaped(ComposeDocument.ReadDraftText(document)));
            Say(when + ", the lines beside its drawings: " + string.Join(" / ", Beside(document)));
        });
        LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, opened.EntryId, Marker);
    }

    /// <summary>The lines that the floating drawings are anchored in, from the top.</summary>
    private static IReadOnlyList<string> Beside(object document)
    {
        SortedDictionary<int, string> lines = new SortedDictionary<int, string>();
        object? shapes = null;
        try
        {
            shapes = ((dynamic)document).Shapes;
            for (int i = 1; i <= (int)((dynamic)shapes!).Count; i++)
            {
                object? shape = null;
                object? anchor = null;
                object? paragraphs = null;
                object? line = null;
                object? range = null;
                try
                {
                    shape = ((dynamic)shapes).Item(i);
                    anchor = ((dynamic)shape!).Anchor;
                    paragraphs = ((dynamic)anchor!).Paragraphs;
                    line = ((dynamic)paragraphs!).Item(1);
                    range = ((dynamic)line!).Range;
                    lines.Add((int)((dynamic)anchor).Start, ((string)((dynamic)range!).Text).Trim());
                }
                finally
                {
                    ComObjects.Release(range);
                    ComObjects.Release(line);
                    ComObjects.Release(paragraphs);
                    ComObjects.Release(anchor);
                    ComObjects.Release(shape);
                }
            }
        }
        finally
        {
            ComObjects.Release(shapes);
        }

        return lines.Values.ToList();
    }

    [Theory]
    [InlineData("Excel.Sheet.12")]
    [InlineData("chart")]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_OfAMailWithAnOfficeObjectOrAChart_KeepsIt(string kind)
    {
        WithDraft("object-" + kind, "none", "<p>Line one</p><p>Line two</p>", draft =>
        {
            In(draft, document => OpenDraftDocument.PutIn(document, kind));
            In(draft, document => Say("as saved: " + OpenDraftDocument.Whole(document) + " read as " + ComposeDocument.ReadDraftText(document)), saveAndClose: true);
            string id = draft.EntryId;
            Say("the saved mail: " + CountHtml(LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id)));
            UpdateDraftOutcome updated = Update(ref id, "a plain body", text: "New body");
            Say("the revised mail: " + CountHtml(LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id)));
            Check(updated.ObjectsKept?.Count == 1, "it is still in the draft: " + string.Join(" ", updated.ObjectsKept ?? Array.Empty<string>()));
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

    /// <summary>
    /// Whether the mail shows <paramref name="words"/>. Word breaks its lines of HTML at any space, and puts a tag of its own
    /// around a word it takes for a misspelt one.
    /// </summary>
    private static bool Shows(string html, string words) =>
        Regex.Replace(Regex.Replace(html, "<[^>]+>", string.Empty), @"\s+", " ").Contains(words, StringComparison.Ordinal);

    private static string End(string html) => OpenDraftDocument.Escaped(html[Math.Max(0, html.Length - 2500)..]);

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

    /// <summary>
    /// Presses Ctrl+Z in the draft's window, its text having the keyboard, and waits for <paramref name="before"/>. For a
    /// while after an Office object went in, Outlook answers no undo, and the key does nothing at all then (2026-12-28, for
    /// longer than 30 seconds on a busy machine): it is pressed again, as a person would, while the draft stands unchanged.
    /// </summary>
    private void PressCtrlZ(DraftOutcome draft, string before, string after)
    {
        OpenDraftReading? open = LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker);
        Assert.NotNull(open);
        string untouched = string.Empty;
        In(draft, document => untouched = OpenDraftDocument.Whole(document));
        string now = untouched;
        int presses = 0;
        for (int i = 0; i < 120 && now != before; i++)
        {
            if (i % 20 == 0)
            {
                if (now != untouched)
                {
                    break;
                }

                TestWin32.TakeForeground(open!.Window);
                Thread.Sleep(500);
                if (TestWin32.GetForegroundWindow() != open.Window || !TestInput.Press(ControlKey, ZKey))
                {
                    _wrong.Add("the draft's window did not get the keyboard, so Ctrl+Z was not pressed after " + after);
                    return;
                }

                presses++;
            }

            Thread.Sleep(500);
            In(draft, document => now = OpenDraftDocument.Whole(document));
        }

        Say(string.Create(CultureInfo.InvariantCulture, $"Ctrl+Z after {after}, pressed {presses} time(s): ")
            + (now == before ? "everything is back" : "NOT everything is back: " + now));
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

        Check(selected == null || PictureSize.Replace(selection.Text, "[[picture:$1]]") == selected, "the selection reads \"" + OpenDraftDocument.Escaped(selected ?? string.Empty) + "\"");
        (bool written, string? error) = selection.Replace(document, text, DraftWriteOptions.KeepEverything, out _);
        Check(written, "the edit of the selection goes through: " + (error ?? "no error"));
    }

    private void Refused(object document, string what, string? why)
    {
        using DraftSelection? selection = DraftSelection.Take(document, out string? refusal);
        Say(what + " selected: " + (refusal ?? "taken as " + OpenDraftDocument.Escaped(selection!.Text)));
        Check(selection == null && (why == null || refusal == why), what + " cannot be edited");
    }

    /// <summary>A picture's marker, which says its size as well.</summary>
    private static readonly Regex PictureSize = new(@"\[\[picture:(\d+) \d+x\d+\]\]");

    /// <summary>As <see cref="OpenDraftDocument.Whole"/>, with the equations.</summary>
    private static string Whole(object document) => "equations " + Equations(document) + " " + OpenDraftDocument.Whole(document);

    private void UndoTo(object document, string before, string what)
    {
        Check((bool)((dynamic)document).Undo(1), "something to undo after " + what);
        string now = Whole(document);
        Say("one undo after " + what + ": " + (now == before ? "everything is back" : "NOT everything is back: " + now));
        Check(now == before, "one undo takes back " + what);
    }

    private static string Equations(object document)
    {
        object? equations = null;
        try
        {
            equations = ((dynamic)document).OMaths;
            int count = (int)((dynamic)equations!).Count;
            string all = count.ToString(CultureInfo.InvariantCulture) + " ";
            for (int i = 1; i <= count; i++)
            {
                object? equation = null;
                object? range = null;
                try
                {
                    equation = ((dynamic)equations)[i];
                    range = ((dynamic)equation!).Range;
                    all += "<" + OpenDraftDocument.Escaped((string?)((dynamic)range!).Text ?? string.Empty) + ">";
                }
                finally
                {
                    ComObjects.Release(range);
                    ComObjects.Release(equation);
                }
            }

            return all;
        }
        finally
        {
            ComObjects.Release(equations);
        }
    }

    /// <summary>Puts an equation in place of <paramref name="word"/>, as Insert > Equation and its text typed do.</summary>
    private static string AddEquation(object document, string word, string linear)
    {
        object? range = null;
        object? equations = null;
        object? added = null;
        object? equation = null;
        try
        {
            (int start, int end) = OpenDraftDocument.Find(document, word);
            range = ((dynamic)document).Range(start, end);
            ((dynamic)range!).Text = linear;
            equations = ((dynamic)document).OMaths;
            added = ((dynamic)equations!).Add(range);
            equation = ((dynamic)equations)[1];
            ((dynamic)equation!).BuildUp();
            return "yes";
        }
        finally
        {
            ComObjects.Release(equation);
            ComObjects.Release(added);
            ComObjects.Release(equations);
            ComObjects.Release(range);
        }
    }

    private static void Delete(object document, int start, int end) => WithRange(document, start, end, range => _ = range.Delete());

    private static void TypeAt(object document, int at, string text) => WithRange(document, at, at, range => range.InsertBefore(text));

    private static void WithRange(object document, int start, int end, Action<dynamic> work)
    {
        object? range = null;
        try
        {
            range = ((dynamic)document).Range(start, end);
            work(range!);
        }
        finally
        {
            ComObjects.Release(range);
        }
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

    private void Check(bool right, string what)
    {
        if (!right)
        {
            _wrong.Add(what);
            Say("WRONG: " + what);
        }
    }

    /// <summary>What a mail's HTML holds of a picture, a table and an Office object, as one line.</summary>
    private static string CountHtml(string html)
    {
        int Count(string sought) => Regex.Matches(html, Regex.Escape(sought), RegexOptions.IgnoreCase).Count;

        return $"{html.Length} characters, <img {Count("<img")}, cid: {Count("src=\"cid:")}, <table {Count("<table")}, "
            + $"<o:OLEObject {Count("<o:OLEObject")}, <v:shape {Count("<v:shape ")}, <v:rect {Count("<v:rect")}";
    }

    private void Say(string line) => _output.WriteLine("EDIT " + line);
}
