// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A reply to a mail that asks for answers at another address than it came from says so, with both addresses.</summary>
public sealed class AnswersElsewhereTests
{
    private const string Ann = "ann@example.com";

    /// <summary>A mail that came in, with who gets the answers to it. Public, because the reader's dynamic calls are bound from another assembly.</summary>
    public sealed class Mail
    {
        public int Class => 43;

        public FakeOutlookList ReplyRecipients { get; init; } = FakeOutlookList.Of();
    }

    private static Mail Asking(params (string? Name, string? Address)[] people) =>
        new() { ReplyRecipients = FakeOutlookList.Of(people.Select(p => (object)new FakeOutlookRecipient(p.Name, p.Address)).ToArray()) };

    [Fact]
    public void AReplyThatGoesToAnotherAddress_NamesBoth()
    {
        Assert.Equal(
            "This reply goes to pay@example.net, because the mail asks for that, and not to ann@example.com, the address it came from. "
                + "Tell the user: a mailing list asks it, and a false mail can too.",
            AnswersElsewhere.Advice(Asking(("Ann", "pay@example.net")), Ann));
        Assert.StartsWith(
            "This reply goes to pay@example.net and 2 more, because",
            AnswersElsewhere.Advice(Asking(("Ann", "pay@example.net"), (null, "b@example.net"), (null, "c@example.net")), Ann),
            StringComparison.Ordinal);
    }

    [Fact]
    public void AReplyThatGoesToTheSender_SaysNothing()
    {
        Assert.Null(AnswersElsewhere.Advice(Asking(), Ann));
        Assert.Null(AnswersElsewhere.Advice(Asking(("Ann", "ANN@example.com")), Ann));
        Assert.Null(AnswersElsewhere.Advice(Asking(("The list", "list@example.com"), ("Ann", Ann)), Ann));
    }

    /// <summary>An address in Exchange's own form can be the sender's, so nothing is claimed of it.</summary>
    [Fact]
    public void WhatCannotBeCompared_IsNotClaimed()
    {
        Assert.Null(AnswersElsewhere.Advice(Asking(("Ann", "/o=Example/ou=Group/cn=Recipients/cn=ann")), Ann));
        Assert.Null(AnswersElsewhere.Advice(Asking(("Ann", "pay@example.net")), "/o=Example/ou=Group/cn=Recipients/cn=ann"));
        Assert.Null(AnswersElsewhere.Advice(Asking(("Ann", "pay@example.net")), null));
        Assert.Null(AnswersElsewhere.Advice(new Mail { ReplyRecipients = FakeOutlookList.Of().Refusing(0) }, Ann));
        Assert.Null(AnswersElsewhere.Advice(new FakeOutlookNote(), Ann));
    }

    /// <summary>The COM host makes the sentence, and it stands in the answer of the tool.</summary>
    [Fact]
    public void TheSentence_CrossesThePipe_AndStandsInTheAnswer()
    {
        ComDraftCreateResult made = new(
            new ComDraftInfo("AA", "Work", "BB", "Drafts", "CC", "RE: Offer", Ann, null, null, new[] { new ComRecipientInfo("to", null, "pay@example.net") }),
            accountResolved: true, signatureInjected: false, movedToDrafts: false, initialSaveFolderName: null, displayed: false)
        {
            ReplyToAdvice = "This reply goes elsewhere.",
        };
        ComDraftCreateResult arrived = JsonSerializer.Deserialize<ComDraftCreateResult>(JsonSerializer.Serialize(made, ComHostProtocol.Json), ComHostProtocol.Json)!;
        using MailService service = new(DirectGateway.WithoutOutlook(), null, null);

        DraftOutcome answer = service.ToDraftOutcome("reply", arrived, null, "DD", ComDraftBody.FromText("Yes."), Array.Empty<string>(), Array.Empty<DraftAttachmentFile>());

        Assert.Equal("This reply goes elsewhere.", answer.ReplyToAdvice);
    }
}
