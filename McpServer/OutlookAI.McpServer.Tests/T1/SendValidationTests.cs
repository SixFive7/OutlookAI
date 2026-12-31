// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1 argument validation for the send operation: rejections that must happen BEFORE
/// any COM work. The gateway is constructed with autostart disabled, so an accidental
/// COM touch fails loudly instead of passing (same discipline as DraftValidationTests).
/// </summary>
public sealed class SendValidationTests : IDisposable
{
    private readonly MailService _service = new(new ComGateway(allowStartingOutlook: false));

    public void Dispose()
    {
        _service.Dispose();
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void Send_RequiresId(string? id)
    {
        Assert.Throws<ArgumentException>(() => _service.Send(id!));
    }

    [Fact]
    public void Send_UnknownHitId_RejectedBeforeCom()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() => _service.Send("h424242"));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Send_NonHexShortId_RejectedBeforeCom()
    {
        Assert.Throws<ArgumentException>(() => _service.Send("not-a-draft-id"));
    }

    [Fact]
    public void TheUsersWords_SkipTheQuestion_NeverTheIdChecks()
    {
        // Q257: user_direction lets a send go out without a preview; it does not let an id through that is
        // none, and nothing reaches Outlook either way.
        const string Words = "Send it yourself when it is done, don't ask me.";

        Assert.Throws<ArgumentException>(() => _service.Send("  ", userDirection: Words));
        ArgumentException unknown = Assert.Throws<ArgumentException>(() => _service.Send("h424242", userDirection: Words));
        Assert.Contains("Unknown id", unknown.Message, StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => _service.Send("not-a-draft-id", userDirection: Words));
    }

    /// <summary>
    /// A send that is KILLED mid-flight tells the caller the mail may be in the Outbox.
    /// <para>
    /// This is the one path where the caller knows least and used to be told least. A
    /// deadline expiry lands somewhere between <c>MailItem.Send()</c> executing inside
    /// Outlook and the answer reaching us, so the mail may already have been submitted -
    /// Outlook creates and submits a message in a folder, usually the Outbox - and the
    /// draft's EntryID is gone with it. The neighbouring <c>SendCallFailed</c> branch has
    /// said "The mail MAY be sitting in the Outbox - verify before retrying" since it was
    /// written; the kill path handed back the generic "Outlook did not respond ... the COM
    /// host was restarted" instead, which mentions no mail at all.
    /// </para>
    /// <para>
    /// Until Q257 (2026-12-21) it also said "Do NOT simply send again": the confirm token was
    /// spent, so re-confirming was how a duplicate went out. Now a second <c>send</c> with the
    /// same id cannot send twice - the draft reads as sent or waiting in the Outbox, or the audit
    /// log holds its <c>send</c> line - so that repeat is the advice, and what is left to warn
    /// against is the one duplicate nothing mechanical stops: the mail written again as a new
    /// draft.
    /// </para>
    /// <para>
    /// Pinned as a pure function because reaching the real path needs a real Outlook wedged
    /// in a window of milliseconds.
    /// </para>
    /// </summary>
    [Fact]
    public void AKilledSend_TellsTheCallerTheMailMayBeInTheOutbox()
    {
        string message = MailService.DescribeSendOutcomeUnknown("Outlook did not respond to 'TrySendDraft' within 300000 ms.");

        Assert.Contains("Outbox", message, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);

        // The instruction, not just the diagnosis: an agent that only reads "it failed" will
        // write the mail again, and that is the outcome this exists to prevent. The repeat it
        // is told to make instead is the one that cannot send twice.
        Assert.Contains("Call send again with the SAME id", message, StringComparison.Ordinal);
        Assert.Contains("Never write the mail again", message, StringComparison.Ordinal);
        Assert.DoesNotContain("Do NOT simply send again", message, StringComparison.Ordinal);
        Assert.Contains("Sent Items", message, StringComparison.Ordinal);

        // And the underlying failure survives, so the report still says what actually broke.
        Assert.Contains("TrySendDraft", message, StringComparison.Ordinal);
    }
}
