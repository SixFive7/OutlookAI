// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the add-in leaves of a mail's window once the mail is closed.</summary>
public sealed partial class LivePaneTests
{
    /// <summary>How many replies are shown and closed. A window that stays behind stays for each of them.</summary>
    private const int RepliesClosed = 6;

    /// <summary>
    /// A reply that was shown and closed leaves no hidden window behind once the mail server makes the next one.
    /// Outlook then throws away the window it keeps (<see cref="KeptComposeWindow"/>), and can do so only when nobody
    /// holds it any more, not even the callback of the add-in's ribbon (runbook 4.15).
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void RepliesThatWereShownAndClosed_LeaveNoWindowBehind() => OnTheTestedAddIn(DriveRepliesShownAndClosed);

    private void DriveRepliesShownAndClosed()
    {
        PaneControls.ParkPointer();
        try
        {
            string subject = _fixture.TaggedSubject("pane-windows");
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The mail to reply to.", attachmentPath: null);
            string seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
            ReplyShownAndClosed(seed);
            int before = MailWindows();
            for (int i = 0; i < RepliesClosed; i++)
            {
                ReplyShownAndClosed(seed);
            }

            int after = MailWindows();
            _output.WriteLine($"windows of closed mails: {before} before, {after} after {RepliesClosed} replies");
            Assert.True(after <= before, $"{RepliesClosed} replies that were shown and closed left {after - before} hidden window(s) in Outlook");
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            PaneControls.ParkPointer();
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>A reply that the product makes and shows, closed again once its pane is there.</summary>
    private void ReplyShownAndClosed(string seed)
    {
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "reply_draft");
        DraftOutcome reply = Service.ReplyDraft(seed, "The agent's text " + Marker, replyAll: false, display: true, signature: "none");
        IntPtr window = WaitFor(
            "the reply's window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, reply.EntryId, Marker), r => r.Window != IntPtr.Zero).Window;
        _ = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(window, "WindowsForms10.BUTTON", "Edit current draft"));
        Assert.True(LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, reply.EntryId, Marker), "the reply's window must be open");
        TryDeleteArtifact(reply.EntryId);
        Thread.Sleep(500);
    }

    private int MailWindows() => OutlookWindowReadings.Take(Marker).Count(f => f.Kind == "message");
}
