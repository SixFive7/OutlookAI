// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The title of the mail in the pane's requests, and the title that an answer gives the mail. Every title here carries
/// the run's tag, Claude's too, so that the cleanup finds the mail by any of them.
/// </summary>
public sealed partial class LivePaneTests
{
    private const ushort ControlKey = 0x11;
    private const ushort EndKey = 0x23;

    /// <summary>
    /// An edit gives the mail the title that the answer names, and the pane says what it was; the next request says
    /// whose the title is. A title typed while Claude works counts as typed text, also before Outlook has it, and
    /// stays. "Draft new email" is told the person's title and never one of Claude's. When its answer names no title,
    /// the one from before Claude's comes back.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnAnswerGivesTheMailATitle_AndOneThePersonTypedStays() => OnTheTestedAddIn(DriveTheTitle);

    /// <summary>A reply keeps Outlook's title; when an answer names another one, it stays in the thread of the mail it answers.</summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    [Trait("Requires", "Transport")]
    public void AReplyKeepsItsTitle_AndItsThreadWhenItGetsAnother() => OnTheTestedAddIn(DriveTheTitleOfAReply);

    private void DriveTheTitle()
    {
        using TestSignature signature = TestSignature.Create(Marker, "T");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "No answer was chosen " + Marker);
        string opening = _fixture.TaggedSubject("pane-title");
        string claudes = _fixture.TaggedSubject("title-by-claude");
        string next = _fixture.TaggedSubject("title-of-a-new-draft");
        const string typed = " and typed by hand";

        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, opening,
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            (IntPtr window, IntPtr edit) = OpenedPane(draft);
            IntPtr fresh = WaitForWindow("the pane's Draft new email button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Draft new email"));
            standIn.Behave(StandInBehaviour.Holding);

            // 1. The title the mail opened with, and another one in the answer.
            ClickOnceEnabled(edit);
            string first = WaitForCall(standIn, 1);
            AssertHolds(first, "as it was when the user opened it:", opening, "Keep it exactly as it is");
            standIn.Release("[[title: " + claudes + "]]\nAnswer one");
            WaitForThePanesWord(window, standIn, "Claude changed the title; it was \"" + opening + "\".");
            Assert.Equal(claudes, TitleOf(draft));
            string text = AssertDraft(draft, holds: new[] { "Answer one" }, not: new[] { "title" });

            // 2. A title typed while Claude works, and the keyboard still in its box as the answers come.
            ClickOnceEnabled(edit);
            AssertHolds(WaitForCall(standIn, 2), "The title it has now, which you wrote earlier:", claudes, opening);
            TypeAtTheEndOfTheTitle(window, typed);
            Assert.Equal(claudes, TitleOf(draft)); // Outlook does not have the typed title yet, so the pane has to read the box
            standIn.Release("Answer that comes too late");
            AssertHolds(WaitForCall(standIn, 3), "The title it has now, which the user typed:", claudes + typed);
            Assert.Equal(text, AssertDraft(draft, holds: new[] { "Answer one" }, not: new[] { "too late" }));
            standIn.Release("Answer three");
            _ = WaitFor("the third answer in the draft", () => ReadOpenDraftWhileThePaneWrites(draft.EntryId),
                r => r.DraftText.Contains("Answer three", StringComparison.Ordinal) && standIn.RunningCount() <= 1);
            Assert.DoesNotContain("title", PaneControls.ReadStatus(window), StringComparison.Ordinal);
            Assert.True(LiveOutlookTestMailer.SaveOpenDraft(Hub, draft.EntryId, Marker), "the draft's window must be open to be saved");
            Assert.Equal(claudes + typed, TitleOf(draft));

            // 3. A new draft is told the person's title. An answer that names another all the same changes it, and the
            // pane says the old one.
            PressDraftNewEmailTwice(standIn, window, fresh);
            string anew = WaitForCall(standIn, 4);
            AssertHolds(anew, "The title it has now, which the user typed:", claudes + typed, "The user chose it");
            standIn.Release("[[title: " + next + "]]\nA new text");
            WaitForThePanesWord(window, standIn, "Claude changed the title; it was \"" + claudes + typed + "\".");
            Assert.Equal(next, TitleOf(draft));

            // 4. The next one hears nothing of Claude's title. Without a title in its answer the mail gets its first
            // one again.
            PressDraftNewEmailTwice(standIn, window, fresh);
            string again = WaitForCall(standIn, 5);
            AssertHolds(again, opening, "Keep it exactly as it is");
            Assert.DoesNotContain(next, again, StringComparison.Ordinal);
            Assert.DoesNotContain(claudes, again, StringComparison.Ordinal);
            standIn.Release("A newer text");
            WaitForThePanesWord(window, standIn, "The title is the one the mail opened with again; it was \"" + next + "\".");
            Assert.Equal(opening, TitleOf(draft));
            Assert.Equal(5, BodyPrompts(standIn).Count);
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of the title");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private void DriveTheTitleOfAReply()
    {
        using TestSignature signature = TestSignature.Create(Marker, "U");
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "Agreed, and thank you.");
        string subject = _fixture.TaggedSubject("pane-title-seed");
        string other = "RE: " + _fixture.TaggedSubject("pane-title-other");

        PaneControls.ParkPointer();
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The mail to reply to. " + Marker, attachmentPath: null);
        ComMailBrief seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
        DraftOutcome draft = Service.ReplyDraft(seed.EntryId, "Agreed.", replyAll: false, display: true, signature: "none");
        try
        {
            (IntPtr window, IntPtr edit) = OpenedPane(draft);
            string title = TitleOf(draft);
            (string topic, string index) = ThreadOf(draft);
            Assert.EndsWith(subject, title, StringComparison.Ordinal);
            Assert.NotEqual(subject, title);

            ClickOnceEnabled(edit);
            AssertHolds(WaitForCall(standIn, 1), title, "Keep it exactly as it is, the mark of a reply or a forward included");
            WaitForThePanesWord(window, standIn, "Claude chose the signature \"" + signature.Name + "\".");
            Assert.Equal(title, TitleOf(draft));
            Assert.DoesNotContain("title", PaneControls.ReadStatus(window), StringComparison.Ordinal);

            standIn.Behave(StandInBehaviour.Holding);
            ClickOnceEnabled(edit);
            _ = WaitForCall(standIn, 2);
            standIn.Release("[[title: " + other + "]]\nAgreed, and thank you.");
            WaitForThePanesWord(window, standIn, "Claude changed the title; it was \"" + title + "\".");
            Assert.True(LiveOutlookTestMailer.SaveOpenDraft(Hub, draft.EntryId, Marker), "the draft's window must be open to be saved");
            Assert.Equal(other, TitleOf(draft));
            Assert.Equal((topic, index), ThreadOf(draft));
            _output.WriteLine($"the reply \"{title}\" is now \"{other}\", in the thread \"{topic}\", {index}");
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of a reply's title");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>The compose window with the pane in it, an instruction typed, and the button "Edit current draft".</summary>
    private (IntPtr Window, IntPtr Edit) OpenedPane(DraftOutcome draft)
    {
        IntPtr window = WaitFor(
            "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
        PaneControls.SetText(
            WaitForWindow("the pane's instruction box", () => PaneControls.Find(window, "WindowsForms10.EDIT", null)), "Rewrite this mail. " + Marker);
        return (window, WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft")));
    }

    private string TitleOf(DraftOutcome draft)
    {
        string title = "";
        Assert.True(LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, draft.EntryId, Marker, (item, _) => title = MailTitle.Read(item)), "the draft's window must be open");
        return title;
    }

    private (string Topic, string Index) ThreadOf(DraftOutcome draft)
    {
        (string, string) thread = ("", "");
        Assert.True(
            LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, draft.EntryId, Marker,
                (item, _) => thread = ((string)((dynamic)item).ConversationTopic, (string)((dynamic)item).ConversationIndex)),
            "the draft's window must be open");
        return thread;
    }

    /// <summary>Types words behind the title in its box, as a person does. The keyboard stays there.</summary>
    private static void TypeAtTheEndOfTheTitle(IntPtr window, string words)
    {
        IntPtr box = WaitForWindow("the title's box", () =>
        {
            IntPtr found = IntPtr.Zero;
            _ = TestWin32.EnumChildWindows(window, (child, _) =>
            {
                found = NativeWindows.GetDlgCtrlID(child) == NativeWindows.TitleBoxId ? child : found;
                return found == IntPtr.Zero;
            }, IntPtr.Zero);
            return found;
        });
        TestWin32.TakeForeground(window);
        Thread.Sleep(500);
        Assert.True(NativeWindows.GetWindowRect(box, out NativeWindows.RECT area), "the title's box must be on the screen");
        Assert.True(TestInput.Click(area.Right - 12, (area.Top + area.Bottom) / 2) && TestInput.Press(ControlKey, EndKey), "Windows must take the click");
        Thread.Sleep(500);
        Assert.Equal(window, TestWin32.GetForegroundWindow());
        Assert.All(words, c =>
        {
            Thread.Sleep(40);
            Assert.True(TestInput.Type(c), "Windows must take the keys");
        });
        Thread.Sleep(500);
        PaneControls.ParkPointer();
    }
}
