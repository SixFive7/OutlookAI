// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pictures and attachments of a draft as they reach the program that the add-in runs as Claude Code: the exact
/// message is read back.
/// </summary>
public sealed partial class LivePaneTests
{
    private const string Offer = "offerte.pdf";
    private const string Prices = "prijzen.xlsx";
    private const string Archive = "alles.zip";

    /// <summary>
    /// Ten photos are read and drawn in about six seconds on a test machine that has its processors to itself, which it
    /// rarely has.
    /// </summary>
    private static readonly TimeSpan FilesTimeout = TimeSpan.FromMinutes(6);

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessageTimeoutW(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);

    /// <summary>
    /// The first press brings every picture, as it looks in the mail, and every attachment; the next brings only what
    /// is new. A file that is changed while Claude works keeps the answer out, as typed words do. "Draft new email"
    /// brings none, and neither does an edit with the switch off. Reading them leaves the draft as it was.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnEditBringsThePicturesAndAttachments_AndALaterOneOnlyWhatIsNew() =>
        OnTheTestedAddIn(() => WithAFolderForFiles(DriveTheFilesOfADraft));

    /// <summary>A forward brings what came with the mail: the pictures in its text and its attachments, each
    /// once.</summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    [Trait("Requires", "Transport")]
    public void AForwardBringsTheQuotedPictures_AndTheAttachmentsThatCameWithIt() =>
        OnTheTestedAddIn(() => WithAFolderForFiles(DriveTheFilesOfAForward));

    /// <summary>Ten photos and a PDF of 10 MB: Outlook answers again within ten seconds while they are read.</summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void ADraftWithTenPhotosAndALargePdf_KeepsOutlookBusyForAMomentOnly() =>
        OnTheTestedAddIn(() => WithAFolderForFiles(DriveALargeDraft));

    private void DriveTheFilesOfADraft(string folder)
    {
        using TestSignature signature = TestSignature.Create(Marker, "K", pictureSide: 64);
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "No answer was chosen " + Marker);
        RawRegistryValues setting = RawRegistryValues.Capture(@"Software\OutlookAI", DraftSession.FilesSettingValueName);
        byte[] offer = SampleFiles.Bytes(SampleFiles.Pdf("the first offer"));
        byte[] newOffer = SampleFiles.Bytes(SampleFiles.Pdf("the second offer"));
        string plain = FileIn(folder, "plain.png", SampleFiles.Scene(400, 200, ImageFormat.Png));
        string other = FileIn(folder, "other.png", SampleFiles.Scene(400, 200, ImageFormat.Png, Color.Lime));
        string photo = FileIn(folder, "photo.jpg", SampleFiles.Photo(400, 200));

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-files"),
            body: null, display: true, signature: signature.Name, bodyHtml: "<p>One</p><p>Two</p><p>Three " + Marker + "</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window with its signature",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(signature.BodyMarker, StringComparison.Ordinal));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            AskInThePane(opened.Window, "What do you see? " + Marker);

            // A picture above the first line, a photo above the second with its right half cropped away, three attachments.
            InTheDraft(draft, document =>
            {
                OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) =>
                {
                    dynamic shape = shapes.AddPicture(photo, false, true, at);
                    shape.PictureFormat.CropRight = (float)shape.Width / 2;
                    return shape;
                });
                OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(plain, false, true, at));
            });
            OnTheItem(draft, item =>
            {
                OpenDraftDocument.Attach(item, FileIn(folder, Offer, offer));
                OpenDraftDocument.Attach(item, FileIn(folder, Prices, SampleFiles.Workbook("Widget", "12.5")));
                OpenDraftDocument.Attach(item, FileIn(folder, Archive, SampleFiles.Bytes("PK\u0003\u0004 an archive of another kind, " + new string('x', 200))));
            });
            Assert.True(LiveOutlookTestMailer.SaveOpenDraft(Hub, draft.EntryId, Marker), "the draft's window must be open to be saved");

            // 1. The first press brings everything, and leaves the draft as it was.
            standIn.Behave(StandInBehaviour.Holding);
            string before = State(draft);
            ClickOnceEnabled(edit);
            _ = WaitForTheFiles(standIn, opened.Window, 1);
            string said = WaitForThePaneToSay(opened.Window, " go to Claude.");
            Assert.Contains("2 pictures, " + Offer + " and " + Prices + " go to Claude. Only by name: " + Archive + " (", said, StringComparison.Ordinal);
            Assert.Equal(before, State(draft));
            _output.WriteLine("the same after the reading: " + before);

            SentMessage first = Body(standIn, 1);
            _output.WriteLine("sent: " + Listed(first));
            Assert.Equal(3, first.Files.Count);
            Assert.All(first.Files.Take(2), file => Assert.StartsWith("image/", file.MediaType, StringComparison.Ordinal));
            Assert.Equal("rwwb", SampleFiles.Corners(first.Files[0].Bytes));
            Assert.Equal(2.0, Aspect(first.Files[0].Bytes), 1);
            // Word cuts the photo as it is stored, on its side, and turns what is left.
            Assert.Equal("wrww", SampleFiles.Corners(first.Files[1].Bytes));
            Assert.Equal(1.0, Aspect(first.Files[1].Bytes), 1);
            Assert.Equal("application/pdf", first.Files[2].MediaType);
            Assert.Equal(offer, first.Files[2].Bytes);
            Assert.All(first.Files, file => Assert.DoesNotContain(SampleFiles.Camera, Encoding.Latin1.GetString(file.Bytes), StringComparison.Ordinal));
            AssertHolds(first.Words, "\npicture:1:\n", "\npicture:2:\n", "[[picture:1 ", "[[picture:2 ", "\n" + Offer + " (attachment, PDF of 2 pages, ",
                "\n" + Prices + " (attachment, XLSX file, its text without layout and pictures, ", "Widget | 12.5", "\n- " + Archive + " (attachment, ZIP file, ");
            StopTheRequest(opened.Window);

            // An undo takes back the last thing done. That has to be the crop of the photo, and nothing that the
            // reading did.
            InTheDraft(draft, document =>
            {
                float cropped = CropOfSecond(document);
                Assert.True((bool)((dynamic)document).Undo(1), "the crop must be there to be undone");
                Assert.NotEqual(cropped, CropOfSecond(document));
                Assert.True((bool)((dynamic)document).Redo(1), "what was undone must come back");
                Assert.Equal(cropped, CropOfSecond(document));
            });

            // 2. The next press brings nothing again. While Claude works, another file with the same name comes.
            ClickOnceEnabled(edit);
            _ = WaitForCall(standIn, 2);
            _ = WaitForThePaneToSay(opened.Window, "2 pictures, " + Offer + " and " + Prices + " were already sent.");
            SentMessage second = Body(standIn, 2);
            _output.WriteLine("sent: " + Listed(second));
            Assert.Empty(second.Files);
            AssertHolds(second.Words, "Unchanged since the last time: picture:1, picture:2, " + Offer + ", " + Prices + ", " + Archive + ".");
            Assert.DoesNotContain("Widget", second.Words, StringComparison.Ordinal);
            OnTheItem(draft, item =>
            {
                Detach(item, Offer);
                OpenDraftDocument.Attach(item, FileIn(folder, Offer, newOffer));
            });
            standIn.Release("An answer that comes too late " + Marker);

            // 3. Asked again, with the new file alone. Then another picture of the same size takes the place of the
            // first.
            _ = WaitForCall(standIn, 3);
            SentMessage third = Body(standIn, 3);
            _output.WriteLine("sent: " + Listed(third));
            Assert.Equal(newOffer, Assert.Single(third.Files).Bytes);
            AssertHolds(third.Words, "not the " + Offer + " you had before", "Removed: what was " + Offer + " before.",
                "The user changed the pictures or attachments of the email", "your last answer was not used");
            _ = AssertDraft(draft, holds: new[] { "One", "Two" }, not: new[] { "An answer that comes too late" });
            InTheDraft(draft, document =>
            {
                ReplaceFirstPicture(document, other);
            });
            standIn.Release("Another answer that comes too late " + Marker);

            // 4. Asked once more, and this answer goes in, with the pictures where they were.
            _ = WaitForCall(standIn, 4);
            SentMessage fourth = Body(standIn, 4);
            _output.WriteLine("sent: " + Listed(fourth));
            Assert.Equal("r??b", SampleFiles.Corners(Assert.Single(fourth.Files).Bytes));
            _ = Assert.Single(BodyProcesses(standIn));
            standIn.Behave(StandInBehaviour.Answering);
            standIn.Release("The answer " + Marker + "\n[[picture:1]]\n[[picture:2]]");
            _ = WaitForThePaneToSay(opened.Window, "Done!");
            _ = AssertDraft(draft, holds: new[] { "The answer" }, not: new[] { "One", "too late" });
            AssertOnlyTheDraftsOwnRuns(standIn);

            // 5. With the switch off: a conversation without any of them, which has the earlier edit.
            RawRegistryValues.Write(@"Software\OutlookAI", DraftSession.FilesSettingValueName, 0, RegistryValueKind.DWord);
            standIn.Behave(StandInBehaviour.Holding);
            ClickOnceEnabled(edit);
            _ = WaitForCall(standIn, 5);
            SentMessage fifth = Body(standIn, 5);
            _output.WriteLine("sent, the switch off: " + Listed(fifth));
            Assert.Empty(fifth.Files);
            AssertHolds(fifth.Words, "## Edit History", "The answer " + Marker, "[[picture:1]]");
            Assert.All(new[] { Offer, Prices, Archive, "Widget" }, name => Assert.DoesNotContain(name, fifth.Words, StringComparison.Ordinal));
            Assert.Equal(2, BodyProcesses(standIn).Count);
            Assert.DoesNotContain("Claude.", PaneControls.ReadStatus(opened.Window), StringComparison.Ordinal);
            StopTheRequest(opened.Window);
            setting.Restore();

            // 6. "Draft new email": again a conversation without any of them, and without what the draft held.
            PressDraftNewEmailTwice(
                standIn, opened.Window, WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Draft new email")));
            _ = WaitForCall(standIn, 6);
            SentMessage sixth = Body(standIn, 6);
            _output.WriteLine("sent, \"Draft new email\": " + Listed(sixth));
            Assert.Empty(sixth.Files);
            Assert.All(new[] { Offer, Prices, Archive, "Widget", "The answer" }, name => Assert.DoesNotContain(name, sixth.Words, StringComparison.Ordinal));
            Assert.Equal(3, BodyProcesses(standIn).Count);
        }
        finally
        {
            setting.Restore();
            CloseAndDelete(draft, "after the pane test of pictures and attachments");
        }

        AssertNothingRuns(standIn, "closing the draft", Stopwatch.StartNew());
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveTheFilesOfAForward(string folder)
    {
        using TestSignature senders = TestSignature.Create(Marker, "L", pictureSide: 48);
        using TestSignature own = TestSignature.Create(Marker, "M", pictureSide: 80);
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: own.Name, bodyAnswer: "No answer was chosen " + Marker);
        byte[] offer = SampleFiles.Bytes(SampleFiles.Pdf("the offer that is forwarded"));
        string picture = FileIn(folder, "quoted.png", SampleFiles.Scene(300, 100, ImageFormat.Png));
        string subject = _fixture.TaggedSubject("pane-files-seed");

        PaneControls.ParkPointer();
        DraftOutcome seedDraft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, subject,
            body: null, display: true, signature: senders.Name, bodyHtml: "<p>Look at this</p><p>It costs less " + Marker + "</p>");
        DraftOutcome? forward = null;
        try
        {
            _ = WaitFor("the first mail's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, seedDraft.EntryId, Marker), r => r.Window != IntPtr.Zero);
            InTheDraft(seedDraft, document => OpenDraftDocument.Insert(document, 2, "inline", (shapes, at) => shapes.AddPicture(picture, false, true, at)));
            OnTheItem(seedDraft, item => OpenDraftDocument.Attach(item, FileIn(folder, Offer, offer)));
            Assert.True(LiveOutlookTestMailer.WorkInOpenDraft(Hub, seedDraft.EntryId, Marker, _ => { }, saveAndClose: true), "the first mail's window must be open");
            DateTime sentUtc = DateTime.UtcNow;
            LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Send, "a mail to forward, sent to self");
            SendOutcome issued = Service.Send(seedDraft.EntryId);
            Assert.True(Service.Send(seedDraft.EntryId, issued.ConfirmToken).Sent, "the first mail must go out");
            ComMailBrief seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);

            forward = Service.ForwardDraft(seed.EntryId, "For your information " + Marker, to: Hub, display: true, signature: own.Name);
            OpenDraftReading opened = WaitFor(
                "the forward's compose window",
                () => LiveOutlookTestMailer.ReadOpenDraft(Hub, forward.EntryId, Marker),
                r => r.Window != IntPtr.Zero && r.SignatureText.Contains(own.BodyMarker, StringComparison.Ordinal));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            AskInThePane(opened.Window, "What was sent to me? " + Marker);
            standIn.Behave(StandInBehaviour.Holding);
            ClickOnceEnabled(edit);
            _ = WaitForTheFiles(standIn, opened.Window, 1);
            SentMessage sent = Body(standIn, 1);
            _output.WriteLine("sent: " + Listed(sent) + "\nthe pane: " + PaneControls.ReadStatus(opened.Window));
            Assert.Equal(new[] { 3.0, 1.0 }, sent.Files.Take(2).Select(file => Math.Round(Aspect(file.Bytes), 1)));
            Assert.Equal(offer, sent.Files[^1].Bytes);
            Assert.Equal(3, sent.Files.Count);
            AssertHolds(sent.Words, "\nquoted picture 1:\n", "\nquoted picture 2:\n", "[quoted picture 1]", "[quoted picture 2]", "\n" + Offer + " (attachment, PDF of 2 pages, ");
            StopTheRequest(opened.Window);
        }
        finally
        {
            if (forward != null)
            {
                CloseAndDelete(forward, "after the pane test of a forward");
            }

            CloseAndDelete(seedDraft, "after the pane test of a forward's first mail");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveALargeDraft(string folder)
    {
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "", bodyAnswer: "No answer was chosen " + Marker);
        byte[] large = SampleFiles.Bytes(SampleFiles.Pdf(new string('x', 10 * 1024 * 1024)));
        List<string> photos = Enumerable.Range(1, 10).Select(i => FileIn(folder, "photo" + i.ToString(CultureInfo.InvariantCulture) + ".jpg", Noise(4000, 3000))).ToList();

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-large"),
            body: null, display: true, signature: "none", bodyHtml: "<p>Ten photos " + Marker + "</p>");
        try
        {
            OpenDraftReading opened = WaitFor(
                "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker), r => r.Window != IntPtr.Zero);
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            foreach (string photo in photos)
            {
                InTheDraft(draft, document => OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(photo, false, true, at)));
            }

            OnTheItem(draft, item => OpenDraftDocument.Attach(item, FileIn(folder, "groot.pdf", large)));
            AskInThePane(opened.Window, "Which photo is the best? " + Marker);
            standIn.Behave(StandInBehaviour.Holding);
            for (int press = 1; press <= 2; press++)
            {
                Stopwatch clock = Stopwatch.StartNew();
                ClickOnceEnabled(edit);
                TimeSpan longest = WaitForTheFiles(standIn, opened.Window, press);
                SentMessage sent = Body(standIn, press);
                _output.WriteLine($"MEASURED press {press}: {sent.Files.Count} files of {sent.Files.Sum(file => (long)file.Bytes.Length)} bytes reached Claude Code "
                    + $"after {clock.Elapsed.TotalSeconds:F1} s; Outlook's window did not answer for {longest.TotalSeconds:F1} s at most");
                Assert.Equal(press == 1 ? 11 : 0, sent.Files.Count);
                Assert.True(longest < TimeSpan.FromSeconds(10), "Outlook did not answer for " + longest);
                StopTheRequest(opened.Window);
            }
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of a large draft");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    // ===== steps

    private void WithAFolderForFiles(Action<string> drive)
    {
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-files-" + Marker)).FullName;
        try
        {
            drive(folder);
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static string FileIn(string folder, string name, byte[] content)
    {
        string path = Path.Combine(folder, name);
        File.WriteAllBytes(path, content);
        return path;
    }

    private void OnTheItem(DraftOutcome draft, Action<object> work) => OnTheItem(draft, (item, _) => work(item));

    private void OnTheItem(DraftOutcome draft, Action<object, object> work) =>
        Assert.True(LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, draft.EntryId, Marker, work), "the draft's window must be open");

    private static void Detach(object item, string name)
    {
        object? attachments = null;
        try
        {
            attachments = ((dynamic)item).Attachments;
            for (int i = (int)((dynamic)attachments!).Count; i > 0; i--)
            {
                object? one = null;
                try
                {
                    one = ((dynamic)attachments)[i];
                    if ((string)((dynamic)one!).FileName == name)
                    {
                        ((dynamic)one).Delete();
                        return;
                    }
                }
                finally
                {
                    ComObjects.Release(one);
                }
            }
        }
        finally
        {
            ComObjects.Release(attachments);
        }

        throw new InvalidOperationException("The draft has no attachment named " + name + ".");
    }

    /// <summary>Takes the first picture out of the draft and puts another in its place at the same size.</summary>
    private static void ReplaceFirstPicture(object document, string path)
    {
        object? shapes = null;
        object? shape = null;
        try
        {
            shapes = ((dynamic)document).InlineShapes;
            shape = ((dynamic)shapes!)[1];
            ((dynamic)shape!).Delete();
        }
        finally
        {
            ComObjects.Release(shape);
            ComObjects.Release(shapes);
        }

        OpenDraftDocument.Insert(document, 1, "inline", (all, at) => all.AddPicture(path, false, true, at));
    }

    private static float CropOfSecond(object document)
    {
        object? shapes = null;
        object? shape = null;
        object? format = null;
        try
        {
            shapes = ((dynamic)document).InlineShapes;
            shape = ((dynamic)shapes!)[2];
            format = ((dynamic)shape!).PictureFormat;
            return (float)((dynamic)format!).CropRight;
        }
        finally
        {
            ComObjects.Release(format);
            ComObjects.Release(shape);
            ComObjects.Release(shapes);
        }
    }

    private string State(DraftOutcome draft)
    {
        string state = string.Empty;
        OnTheItem(draft, (item, document) => state = OpenDraftDocument.State(item, document));
        return state;
    }

    private static SentMessage Body(ClaudeCliStandIn standIn, int number) =>
        standIn.Messages().Where(m => !m.Sent.Words.Contains("## Available Signatures", StringComparison.Ordinal)).ElementAt(number - 1).Sent;

    /// <summary>A message in one line for the test's output: the words around the files, and the kind and size of each
    /// file.</summary>
    private static string Listed(SentMessage message) => string.Join(" ", message.Blocks.SkipLast(1).Select(block =>
        block.Words == null ? "<" + block.MediaType + " of " + block.Bytes.Length + " bytes>" : Escaped(block.Words)));

    private static double Aspect(byte[] file)
    {
        using MemoryStream stream = new(file);
        using Bitmap picture = new(stream);
        return (double)picture.Width / picture.Height;
    }

    private static byte[] Noise(int width, int height)
    {
        using Bitmap small = new(width / 8, height / 8, PixelFormat.Format24bppRgb);
        byte[] red = RandomNumberGenerator.GetBytes(small.Width * small.Height);
        for (int y = 0; y < small.Height; y++)
        {
            for (int x = 0; x < small.Width; x++)
            {
                small.SetPixel(x, y, Color.FromArgb(red[(y * small.Width) + x], x * 255 / small.Width, y * 255 / small.Height));
            }
        }

        using Bitmap picture = new(small, width, height);
        using MemoryStream file = new();
        picture.Save(file, ImageFormat.Jpeg);
        return file.ToArray();
    }

    /// <summary>Puts an instruction in the pane's box. Without one the pane asks for it, and Claude is not asked at
    /// all.</summary>
    private static void AskInThePane(IntPtr window, string instruction) =>
        PaneControls.SetText(WaitForWindow("the pane's instruction box", () => PaneControls.Find(window, "WindowsForms10.EDIT", null)), instruction);

    private string WaitForThePaneToSay(IntPtr window, string word)
    {
        string status = WaitFor<string>("the pane's word \"" + word + "\"", () => PaneControls.ReadStatus(window), s => s.Contains(word, StringComparison.Ordinal));
        _output.WriteLine("pane status: \"" + Escaped(status) + "\"");
        return status;
    }

    private static void StopTheRequest(IntPtr window)
    {
        // Until a second has passed, the pane takes a press on Stop for the second click of a double click on the
        // button. When the draft's files were sent before, the request is with Claude Code sooner than that (0.5 s
        // measured).
        Thread.Sleep(1000);
        PaneControls.Click(WaitForWindow("the pane's Stop button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Stop")));
        _ = WaitFor<string>("the pane's word that it stopped", () => PaneControls.ReadStatus(window), st => st.Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal));
    }

    /// <summary>
    /// Waits until call <paramref name="number"/> for the draft's text has reached Claude Code, longer than for a draft
    /// without files, and writes what the pane showed meanwhile and when. Returns the longest time in which the window
    /// did not answer an empty message.
    /// </summary>
    private TimeSpan WaitForTheFiles(ClaudeCliStandIn standIn, IntPtr window, int number)
    {
        const uint abortWhenHung = 0;
        TimeSpan longest = TimeSpan.Zero;
        string shown = string.Empty;
        for (Stopwatch all = Stopwatch.StartNew(); BodyPrompts(standIn).Count < number;)
        {
            // Without the running time in it, which changes every second.
            string status = PaneControls.ReadStatus(window);
            string words = new(status.Where(c => !char.IsAsciiDigit(c)).ToArray());
            if (words != shown)
            {
                shown = words;
                _output.WriteLine($"after {all.Elapsed.TotalSeconds:F1} s the pane says \"{Escaped(status)}\"");
            }

            Assert.True(all.Elapsed < FilesTimeout, $"call {number} must reach Claude Code within {FilesTimeout.TotalSeconds:F0} s; the pane says \"{Escaped(status)}\"");
            for (Stopwatch asked = Stopwatch.StartNew(); asked.Elapsed < TimeSpan.FromMilliseconds(500);)
            {
                TimeSpan before = asked.Elapsed;
                _ = SendMessageTimeoutW(window, 0, IntPtr.Zero, IntPtr.Zero, abortWhenHung, 60000, out _);
                TimeSpan took = asked.Elapsed - before;
                longest = took > longest ? took : longest;
                Thread.Sleep(10);
            }
        }

        return longest;
    }
}
