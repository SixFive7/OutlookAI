// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Whether a test may touch an item (<see cref="LiveRunItemCheck"/>): only one of this run, in the hub.</summary>
public sealed class LiveRunItemCheckTests
{
    [Fact]
    public void ANewItemsSubjectMustCarryTheTagAndTheRunsMarker()
    {
        Assert.Null(Check.RefusalForNewSubject(Subject, "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject(LiveOutlookTestMailer.SubjectTag + " p4oair20261007100000 seed", "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject("p4" + Marker + " seed", "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject(null, "new_draft"));
    }

    [Fact]
    public void AnItemIsThisRunsOnly_InTheHub_WithTheTagAndTheMarker()
    {
        Assert.Null(Check.RefusalForReading(Hub, "RE: " + Subject, null, Array.Empty<string?>(), "update_draft", addressesMail: false));
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading("real-mailbox@example.invalid", Subject, null, Array.Empty<string?>(), "move_mail", false)!, StringComparison.Ordinal);
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading(Hub, "Real mail", null, Array.Empty<string?>(), "open_in_outlook", false)!, StringComparison.Ordinal);
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading(Hub, LiveOutlookTestMailer.SubjectTag + " an earlier run", null, Array.Empty<string?>(), "discard_draft", false)!, StringComparison.Ordinal);
    }

    [Fact]
    public void WhenTheOperationAddressesMail_SenderAndEveryRecipientMustBeTheHub()
    {
        Assert.Null(Check.RefusalForReading(Hub, Subject, Hub, new string?[] { Hub }, "replyall_draft", addressesMail: true));
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, Hub, new string?[] { Hub, "person@example.invalid" }, "replyall_draft", true)!, StringComparison.Ordinal);
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, "person@example.invalid", Array.Empty<string?>(), "reply_draft", true)!, StringComparison.Ordinal);
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, null, new string?[] { Hub }, "send", true)!, StringComparison.Ordinal);
    }
}
