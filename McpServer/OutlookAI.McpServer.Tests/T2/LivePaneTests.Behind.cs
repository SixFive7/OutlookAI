// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>The pane of a draft that an AI opens while the person is in another program, as with Claude Code in a window beside Outlook.</summary>
public sealed partial class LivePaneTests
{
    /// <summary>
    /// Each of them has its pane before anybody comes to it. Outlook shows the next mail in the window of the last one, and
    /// when that one closed behind another program as well, it does not call the window active, not even once a person
    /// comes to it. Until 2026-12-31 the pane came with that word alone, and the next draft had none.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    public void DraftsThatOpenBehindAnotherProgram_HaveTheirPane() => OnTheTestedAddIn(DriveDraftsBehindAnotherProgram);

    private void DriveDraftsBehindAnotherProgram()
    {
        PaneControls.ParkPointer();
        using Q149ForegroundHolder other = new();
        List<string> without = new();
        DraftOutcome? draft = null;
        void Opens(string what, Action open)
        {
            Assert.True(other.KeepForeground(), "the other program's window cannot keep the front; it is there now: " + other.HasForeground);
            open();
            IntPtr window = WaitFor(
                "the draft's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, draft!.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
            Assert.True(other.HasForeground, what + ": the draft came to the front, so this says nothing about one behind another program");
            System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
            bool has;
            while (!(has = PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft") != IntPtr.Zero) && clock.Elapsed < PaneTimeout)
            {
                Thread.Sleep(100);
            }

            _output.WriteLine($"{what}: {(has ? "its pane is there" : "NO PANE")}, {clock.ElapsedMilliseconds} ms after its window");
            if (!has)
            {
                without.Add(what);
            }
        }

        DraftOutcome New(int i) => Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("pane-behind-" + i),
            "The agent's text " + Marker, display: true, signature: "none");
        try
        {
            Opens("the first draft", () => draft = New(1));
            Opens("that draft, changed by the AI", () => Service.UpdateDraft(draft!.EntryId, body: "The agent's other text " + Marker, display: true));
            Opens("the next draft, after that one was closed", () =>
            {
                Assert.True(LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft!.EntryId, Marker), "the first draft's window must be open");
                draft = New(2);
            });
            Opens("the next draft, changed by the AI", () => Service.UpdateDraft(draft!.EntryId, body: "The agent's other text " + Marker, display: true));
        }
        finally
        {
            if (draft != null)
            {
                CloseAndDelete(draft, "after the pane test on drafts behind another program");
            }
        }

        Assert.Empty(without);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }
}
