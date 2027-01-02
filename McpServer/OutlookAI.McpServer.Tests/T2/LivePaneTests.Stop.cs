// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>Where the keyboard is once a request has ended by Stop.</summary>
public sealed partial class LivePaneTests
{
    /// <summary>
    /// Claude Code does not listen here, so the request goes on for seconds after Stop. Somebody who clicks in the mail
    /// meanwhile and types on keeps the keyboard when it has ended. Without a click it goes back to the button that was
    /// pressed, which <see cref="ARequestEndsWithStop_WithAFailure_OrWithItsDraft_AndANewDraftAsksBeforeItReplacesOne"/> holds.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    public void AfterStop_WhoeverTypesInTheMail_KeepsTheKeyboard() => OnTheTestedAddIn(DriveTypingAfterStop);

    private void DriveTypingAfterStop()
    {
        // Numbers: Outlook corrects none while it is typed, and a button does nothing with one.
        const string whileItEnds = "4711";
        const string afterwards = "0815";
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "", bodyAnswer: "No answer was chosen " + Marker);
        PaneControls.ParkPointer();
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-stop-typing"),
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            IntPtr window = WaitFor(
                "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft"));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(window, "WindowsForms10.EDIT", null));
            IntPtr text = WaitForWindow("the mail's text", () => PaneControls.Find(window, "_WwG", null));
            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            standIn.Behave(StandInBehaviour.Silent);
            _ = WaitForAWorkingRequest(standIn, window, edit, PaneControls.ClickWithTheMouse);

            PaneControls.ClickWithTheMouse(WaitForWindow("the pane's Stop button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Stop")));
            PaneControls.ClickWithTheMouse(text);
            WaitForTheKeyboardOn(text);
            Type(whileItEnds);
            Assert.False(HasStopped(window), "the request had ended before anybody typed, so nothing here says where the keyboard goes then");

            _ = WaitFor<string>("the pane's word that it stopped", () => PaneControls.ReadStatus(window),
                st => st.Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal));
            _ = WaitFor<bool?>("the pane to be on again", () => PaneControls.IsEnabled(edit) ? true : null, on => on == true);
            Thread.Sleep(1000);
            _output.WriteLine("once the request had ended the keyboard was on " + PaneControls.Describe(Q149ForegroundHolder.KeyboardIsAt()));
            Type(afterwards);
            OpenDraftReading typed = WaitFor(
                "what was typed after the end, in the mail", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker),
                r => r.DraftText.Contains(whileItEnds + afterwards, StringComparison.Ordinal));
            _output.WriteLine("the draft: \"" + Escaped(typed.DraftText) + "\"");
            WaitForTheKeyboardOn(text);
            Assert.Single(standIn.Prompts());
        }
        finally
        {
            CloseAndDelete(draft, "after the pane test of typing after Stop");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private static bool HasStopped(IntPtr window) => PaneControls.ReadStatus(window).Contains(ClaudeProgressText.Stopped, StringComparison.Ordinal);

    private static void Type(string keys)
    {
        foreach (char key in keys)
        {
            Assert.True(TestInput.Type(key), "Windows did not take the key");
            Thread.Sleep(50);
        }
    }
}
