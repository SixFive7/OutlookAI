// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A roaming signature given by name to each draft tool (Q157 (a)): the draft's own account's goes in, another
/// account's is refused before anything is saved.
/// <para>
/// THE DEFECT THIS PINS. The check before any COM work judged the name against an account it did not have: only
/// new_draft names one. For a reply, a forward and update_draft it read "not known" as "not the owner" and refused
/// every roaming signature, the draft's own account's included, which v3.1.0.325 had accepted.
/// </para>
/// <para>
/// The stand-in session decides as the COM host does, with the same rule and the account whose draft it is.
/// </para>
/// </summary>
public sealed class RoamingSignatureOnDraftsTests : IDisposable
{
    private const string Jan = "jan@example.com";
    private const string OwnSignature = "Roam (jan@example.com)";
    private const string OtherSignature = "Roam (other@example.com)";
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30";

    private readonly TempSignatureFolder _folder = new TempSignatureFolder();
    private readonly List<ComSignatureOverride?> _received = new();

    public RoamingSignatureOnDraftsTests()
    {
        foreach (string name in new[] { "Office", OwnSignature, OtherSignature })
        {
            _folder.Write(name + ".htm", "<html><body><p>" + name + "</p></body></html>", System.Text.Encoding.ASCII);
        }
    }

    public void Dispose() => _folder.Dispose();

    [Theory]
    [InlineData("new_draft")]
    [InlineData("reply_draft")]
    [InlineData("replyall_draft")]
    [InlineData("forward_draft")]
    [InlineData("update_draft")]
    public void TheDraftsOwnAccountsRoamingSignature_GoesIn(string tool)
    {
        using MailService service = Service(Roaming());

        Call(service, tool, OwnSignature);

        ComSignatureOverride given = Assert.Single(_received)!;
        Assert.Equal(OwnSignature, given.Name);
        Assert.Equal(_folder.PathOf(OwnSignature + ".htm"), given.FilePath, ignoreCase: true);
    }

    [Theory]
    [InlineData("new_draft", false)]
    [InlineData("reply_draft", true)]
    [InlineData("replyall_draft", true)]
    [InlineData("forward_draft", true)]
    [InlineData("update_draft", true)]
    public void AnotherAccountsRoamingSignature_IsRefused_AndNothingIsSaved(string tool, bool decidedInTheComHost)
    {
        using MailService service = Service(Roaming());

        Exception refusal = Assert.ThrowsAny<Exception>(() => Call(service, tool, OtherSignature));

        Assert.Equal("signature_not_usable", refusal switch
        {
            SignatureRefusedException signature => signature.Reason,
            DraftRefusedException draft => draft.Reason,
            _ => refusal.ToString(),
        });
        Assert.Contains("is a roaming signature of other@example.com", refusal.Message, StringComparison.Ordinal);
        Assert.Contains(OwnSignature, refusal.Message, StringComparison.Ordinal);
        if (tool != "new_draft")
        {
            Assert.Contains(tool == "update_draft" ? "The draft is unchanged." : "No draft was created.", refusal.Message, StringComparison.Ordinal);
        }

        Assert.Equal(decidedInTheComHost ? 1 : 0, _received.Count);
    }

    [Theory]
    [InlineData("reply_draft")]
    [InlineData("update_draft")]
    public void WhatIsKnownWithoutTheAccount_IsStillRefusedBeforeOutlookIsAsked(string tool)
    {
        using MailService unknown = Service(Roaming());
        Assert.Throws<SignatureRefusedException>(() => Call(unknown, tool, "No such signature"));

        using MailService disabled = Service(Environment(
            new FakeSignatureSettings().Microsoft365().Policy(SignaturePolicySource.GroupPolicy, disable: true)));
        Assert.Throws<SignatureRefusedException>(() => Call(disabled, tool, OwnSignature));

        Assert.Empty(_received);
    }

    private SignatureEnvironment Roaming() => Environment(new FakeSignatureSettings().Microsoft365());

    private SignatureEnvironment Environment(FakeSignatureSettings settings)
    {
        return SignatureEnvironment.Read(
            settings,
            new FakeProfileAccountRegistry().Add("Outlook", 1, FakeProfileAccountRegistry.Exchange(Jan)),
            _folder.Root, _folder.Directory);
    }

    private MailService Service(SignatureEnvironment environment)
    {
        IOutlookSession session = ForwardingSession.Create((method, args) => Answer(environment, method, args), defaultsForTheRest: true);
        return new MailService(new DirectGateway(session)) { ReadSignatureEnvironment = () => environment };
    }

    private static void Call(MailService service, string tool, string signature)
    {
        switch (tool)
        {
            case "new_draft":
                _ = service.NewDraft(Jan, "someone@example.com", null, "A subject", "Hello", signature: signature);
                return;
            case "reply_draft":
                _ = service.ReplyDraft(DraftId, "Hello", signature: signature);
                return;
            case "replyall_draft":
                _ = service.ReplyDraft(DraftId, "Hello", replyAll: true, signature: signature);
                return;
            case "forward_draft":
                _ = service.ForwardDraft(DraftId, "Hello", "someone@example.com", signature: signature);
                return;
            default:
                _ = service.UpdateDraft(DraftId, signature: signature);
                return;
        }
    }

    private object? Answer(SignatureEnvironment environment, MethodInfo method, object?[]? args)
    {
        switch (method.Name)
        {
            case nameof(IOutlookSession.GetStoreDetails):
                return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
            case nameof(IOutlookSession.TryDescribeFolder):
                return TestFolders.Describe(args);
            case nameof(IOutlookSession.TryGetMailInfo):
                return Snapshot();
            case nameof(IOutlookSession.SnapshotAttachmentsById):
                return Array.Empty<ComAttachmentInfo>();
            case nameof(IOutlookSession.TryCreateNewDraft):
                return Decided(environment, method, args, replyOrForward: false)
                    ? new ComDraftCreateResult(Snapshot(), true, false, 0, 0, false, null, false) : null;
            case nameof(IOutlookSession.TryCreateDerivedDraft):
                return Decided(environment, method, args, replyOrForward: true)
                    ? new ComDraftCreateResult(Snapshot(), true, false, 0, 0, false, null, false) : null;
            case nameof(IOutlookSession.TryUpdateDraft):
                return Decided(environment, method, args, replyOrForward: null)
                    ? new ComDraftUpdateResult(
                        Snapshot(), new[] { "signature" }, Array.Empty<string>(), Array.Empty<ComAttachmentInfo>(),
                        Array.Empty<string>(), Array.Empty<string>(), Array.Empty<string>(),
                        false, false, false, null, false, null, true)
                    : null;
            default:
                return null;
        }
    }

    /// <summary>What OutlookComSession.DecideSignature does with the name it is given, for a draft of <see cref="Jan"/>'s account.</summary>
    private bool Decided(SignatureEnvironment environment, MethodInfo method, object?[]? args, bool? replyOrForward)
    {
        ComSignatureOverride? given = args!.OfType<ComSignatureOverride>().SingleOrDefault();
        _received.Add(given);
        SignatureDecision decision = SignatureSelector.Decide(
            environment, SignatureRequest.Named(given!.Name), new SignatureSendingAccount(Jan, null), replyOrForward, "Outlook");
        if (decision.Refusal == null)
        {
            return true;
        }

        ProxyArgs.SetOut(method, args, "error", ComErrorTokens.With(ComErrorTokens.SignatureRefused, decision.Refusal));
        return false;
    }

    private static ComDraftInfo Snapshot()
    {
        return new ComDraftInfo(
            DraftId, "Work", "store-work", "Drafts", "folder-drafts", "A subject",
            "someone@example.com", null, "conv-1", Array.Empty<ComRecipientInfo>(), "A subject");
    }
}
