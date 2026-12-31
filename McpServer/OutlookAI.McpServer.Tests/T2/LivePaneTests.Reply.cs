// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pane beside a reply that is written in the reading pane, where most replies are. It stands in Outlook's main window and
/// reads and writes the reply there.
/// </summary>
public sealed partial class LivePaneTests
{
    /// <summary>
    /// The pane comes up with the reply. An edit writes around a picture the person put in, "Edit selection only" changes the
    /// selection alone, and one undo takes that back. A request that runs when the reply is popped out into a window of its own
    /// ends, the pane of that window says so, and the reply is there as the person had it.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void AReplyInTheReadingPane_IsWrittenThere_AndARequestEndsWhenItIsPoppedOut() => OnTheTestedAddIn(DriveAReplyInTheReadingPane);

    private void DriveAReplyInTheReadingPane()
    {
        using TestSignature signature = TestSignature.Create(Marker, "R");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "No answer was chosen " + Marker);
        string subject = _fixture.TaggedSubject("pane-reading-pane");
        string quoted = "QUOTED" + Marker;

        PaneControls.ParkPointer();
        _ = Service.GotoFolder(storeId: LiveIds.StoreId(Service, Hub));
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The mail to reply to. " + quoted, attachmentPath: null);
        ComMailBrief seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
        ReadingPaneReply? reply = LiveOutlookTestMailer.ReplyInReadingPane(Hub, seed.EntryId, Marker, out string tried);
        if (reply == null)
        {
            _output.WriteLine(LiveOutlookTestMailer.NoReplyInReadingPane + tried);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            return;
        }

        _output.WriteLine("begun by " + reply.Begun);
        try
        {
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(reply.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(reply.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            IntPtr selection = WaitForWindow("the pane's Edit selection only button", () => PaneControls.Find(reply.Window, "WindowsForms10.BUTTON", "Edit selection only"));
            string title = string.Empty;
            string before = string.Empty;
            InTheReadingPane((item, document) =>
            {
                title = MailTitle.Read(item);
                ((dynamic)document).Range(0, 0).InsertBefore("Typed by hand\r");
                OpenDraftDocument.Insert(document, 1, "inline", (shapes, at) => shapes.AddPicture(signature.PicturePath, false, true, at));
                before = OpenDraftDocument.Whole(document);
            });
            _output.WriteLine("before:    " + before);
            Assert.Contains(quoted, before, StringComparison.Ordinal);
            standIn.Behave(StandInBehaviour.Holding);

            // 1. The answer stands around the picture, above the signature the AI chose and the quoted mail.
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            ClickOnceEnabled(edit);
            AssertHolds(WaitForCall(standIn, 1), "Typed by hand", "[[picture:1", title);
            standIn.Release("Answer one\n[[picture:1]]");
            WaitForThePanesWord(reply.Window, standIn, "The AI chose the signature \"" + signature.Name + "\".");
            string after = string.Empty;
            string text = string.Empty;
            InTheReadingPane((_, document) =>
            {
                after = OpenDraftDocument.Whole(document);
                text = ComposeDocument.ReadDraftText(document);
                Assert.Contains(signature.BodyMarker, ComposeDocument.ReadSignatureText(document), StringComparison.Ordinal);
            });
            _output.WriteLine("answered:  " + after);
            Assert.StartsWith("Answer one", text, StringComparison.Ordinal);
            Assert.DoesNotContain("Typed by hand", after, StringComparison.Ordinal);
            Assert.Contains(quoted, after, StringComparison.Ordinal);
            Assert.True(ShapesIn(after) > ShapesIn(before), "the person's picture and the signature's must both be there");

            // 2. A selection in the reading pane.
            InTheReadingPane((_, document) =>
            {
                (int start, int end) = OpenDraftDocument.Find(document, "one");
                OpenDraftDocument.Select(document, start, end);
            });
            PaneControls.Click(selection);
            Assert.Contains("The user selected this part of the draft.", WaitForCall(standIn, 2), StringComparison.Ordinal);
            standIn.Release("two");
            WaitForThePanesWord(reply.Window, standIn, "Done!");
            InTheReadingPane((_, document) =>
            {
                Assert.Equal(TextIn(after).Replace("Answer one", "Answer two", StringComparison.Ordinal), TextIn(OpenDraftDocument.Whole(document)));
                Assert.True((bool)((dynamic)document).Undo(1));
                Assert.Equal(after, OpenDraftDocument.Whole(document));
            });

            // 3. Popped out while Claude works.
            ClickOnceEnabled(edit);
            _ = WaitForCall(standIn, 3);
            InTheReadingPane((item, _) => ((dynamic)item).Display());
            IntPtr own = IntPtr.Zero;
            _ = WaitForWindow("the reply's own window", () =>
            {
                _ = LiveOutlookTestMailer.WorkInTaggedWindows(Hub, Marker, (_, _, window) => own = window);
                return own;
            });
            _ = WaitFor<string>("the word of the pane in the reply's own window", () => PaneControls.ReadStatus(own),
                said => said.Contains(ClaudeProgressText.LeftWithItsReply, StringComparison.Ordinal));
            AssertNothingRuns(standIn, "the reply left the reading pane", System.Diagnostics.Stopwatch.StartNew());
            _ = LiveOutlookTestMailer.WorkInTaggedWindows(Hub, Marker, (inspector, _, _) =>
            {
                object document = ((dynamic)inspector).WordEditor;
                try
                {
                    Assert.Equal(TextIn(after), TextIn(OpenDraftDocument.Whole(document)));
                }
                finally
                {
                    ComObjects.Release(document);
                }
            });
        }
        finally
        {
            LiveOutlookTestMailer.LeaveReadingPane(Hub, Marker, reply);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            PaneControls.ParkPointer();
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void InTheReadingPane(Action<object, object> work) =>
        Assert.True(LiveOutlookTestMailer.WorkInReadingPane(Hub, Marker, work), "the reply must stand in the reading pane");
}
