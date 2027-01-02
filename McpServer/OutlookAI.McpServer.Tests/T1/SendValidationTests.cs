// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The arguments <c>send</c> refuses before it asks Outlook for anything. The gateway may not start Outlook, so a call that
/// reaches for it fails here.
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
        // user_direction lets a send go out without a preview. It lets no id through that is none.
        const string Words = "Send it yourself when it is done, don't ask me.";

        Assert.Throws<ArgumentException>(() => _service.Send("  ", userDirection: Words));
        ArgumentException unknown = Assert.Throws<ArgumentException>(() => _service.Send("h424242", userDirection: Words));
        Assert.Contains("Unknown id", unknown.Message, StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => _service.Send("not-a-draft-id", userDirection: Words));
    }

    /// <summary>
    /// A send whose answer never came tells the caller that the mail may be in the Outbox. The time can run out between Outlook's own
    /// <c>Send()</c> and its answer, so the mail may have gone already.
    /// <para>
    /// A second <c>send</c> with the same id cannot send twice - the draft reads as sent or waiting in the Outbox, or the audit log holds
    /// its <c>send</c> line - so that repeat is the advice. What is left to warn against is the one duplicate nothing stops: the mail
    /// written again as a new draft.
    /// </para>
    /// <para>
    /// Only the text is tested: to get here a real Outlook would have to hang within a few milliseconds.
    /// </para>
    /// </summary>
    [Fact]
    public void AKilledSend_TellsTheCallerTheMailMayBeInTheOutbox()
    {
        string message = MailService.DescribeSendOutcomeUnknown("Outlook did not respond to 'TrySendDraft' within 300000 ms.");

        Assert.Contains("Outbox", message, StringComparison.Ordinal);
        Assert.Contains("UNKNOWN", message, StringComparison.Ordinal);

        // What to do, and not only what happened: an agent that reads no more than "it failed" writes the mail again.
        Assert.Contains("Call send again with the SAME id", message, StringComparison.Ordinal);
        Assert.Contains("Never write the mail again", message, StringComparison.Ordinal);
        Assert.DoesNotContain("Do NOT simply send again", message, StringComparison.Ordinal);
        Assert.Contains("Sent Items", message, StringComparison.Ordinal);

        // And what broke.
        Assert.Contains("TrySendDraft", message, StringComparison.Ordinal);
    }
}
