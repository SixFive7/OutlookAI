// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the draft tools ask of Outlook and what they say of its answer, on a session that keeps what it was asked. A
/// recipient that arrives in the wrong list, or a reply to one that is made as a reply to all, is mail for the wrong person,
/// so each is held by its name on the way.
/// </summary>
public sealed class DraftRequestTests
{
    private const string Own = "me@example.com";

    private static readonly string DraftId = string.Concat(Enumerable.Repeat("CD02EF03AB05", 8)) + "00000000";

    private readonly Dictionary<string, object?> _asked = new(StringComparer.Ordinal);

    private ComRecipientInfo[] _recipients = [new ComRecipientInfo("to", "Bob", "bob@example.com")];
    private string? _refusal;
    private bool _windowsNotRead;
    private int _linkedPictures;

    [Theory]
    [InlineData("new_draft", null)]
    [InlineData("reply_draft", ComDerivedDraftKind.Reply)]
    [InlineData("replyall_draft", ComDerivedDraftKind.ReplyAll)]
    [InlineData("forward_draft", ComDerivedDraftKind.Forward)]
    [InlineData("update_draft", null)]
    public void EveryRecipient_ArrivesInTheListItWasGivenIn(string tool, ComDerivedDraftKind? kind)
    {
        _ = Call(tool, to: "to@example.com", cc: "cc@example.com; cc2@example.com", bcc: "bcc@example.com");

        ComDraftOptions? options = _asked.Values.OfType<ComDraftOptions>().SingleOrDefault();
        Assert.Equal(tool.StartsWith("reply", StringComparison.Ordinal) ? [] : ["to@example.com"], List("toRecipients"));
        Assert.Equal(["cc@example.com", "cc2@example.com"], options?.CcRecipients ?? List("ccRecipients"));
        Assert.Equal(["bcc@example.com"], options?.BccRecipients ?? List("bccRecipients"));
        Assert.Equal(kind, _asked.GetValueOrDefault("kind"));
    }

    /// <summary>The person who checks the draft would not see it, and the one who gets the mail would.</summary>
    [Theory]
    [InlineData("new_draft")]
    [InlineData("reply_draft")]
    [InlineData("forward_draft")]
    [InlineData("update_draft")]
    public void WhatNobodyWouldSee_DoesNotGoIntoADraft(string tool)
    {
        _ = Call(tool, body: "On Mon\U000E0041\U000E0042day.", subject: "The\u0013 plan");

        Assert.Equal("On Monday.", Assert.Single(_asked.Values.OfType<ComDraftBody>()).Text);
        Assert.Equal("The plan", _asked.GetValueOrDefault("subject") ?? _asked.Values.OfType<ComDraftOptions>().Single().SubjectOverride);
    }

    /// <summary>Outlook answers the sender of a mail, and of a mail the user sent that is the user.</summary>
    [Theory]
    [InlineData("reply_draft", "ME@example.com", true)]
    [InlineData("reply_draft", "me@example.com;bob@example.com", false)]
    [InlineData("reply_draft", "bob@example.com", false)]
    [InlineData("reply_draft", "", false)]
    [InlineData("new_draft", "me@example.com", false)]
    public void AReplyThatOnlyItsSenderGets_IsSaid(string tool, string recipients, bool said)
    {
        _recipients = recipients.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(a => new ComRecipientInfo("to", null, a)).ToArray();

        Assert.Equal(said ? MailService.ReplyToOneselfAdvice : null, Call(tool, to: "me@example.com").RecipientsAdvice);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AnUpdateWhereAWindowGaveNoAnswer_SaysThatItCanStillShowTheOldText(bool notRead)
    {
        _windowsNotRead = notRead;

        Assert.Equal(notRead ? MailService.WindowsNotReadAdvice : null, Assert.IsType<UpdateDraftOutcome>(Call("update_draft")).WindowAdvice);
    }

    [Theory]
    [InlineData("new_draft", 0, null)]
    [InlineData("new_draft", 1, "One picture in the text is only a link to a file,")]
    [InlineData("reply_draft", 2, "2 pictures in the text are only links to files,")]
    [InlineData("update_draft", 0, null)]
    [InlineData("update_draft", 1, "One picture in the text is only a link to a file,")]
    public void APictureThatOutlookDidNotStore_IsSaid(string tool, int linked, string? said)
    {
        _linkedPictures = linked;

        string? advice = Call(tool).LinkedPicturesAdvice;

        Assert.Equal(said, advice?[..said!.Length]);
    }

    [Theory]
    [InlineData(ComposeDocument.SignatureFileMissing, "signature_file_missing", "is missing on disk")]
    [InlineData(ComposeDocument.SignatureFileEmpty, "signature_not_usable", "has nothing in it")]
    public void ASignatureWithoutAUsableFile_IsARefusal_ThatSaysTheDraftIsUnchanged(string token, string reason, string said)
    {
        _refusal = token;

        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => Call("update_draft"));

        Assert.Equal(reason, refusal.Reason);
        Assert.Contains(said, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("The draft is unchanged", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, refusal.Answer.Outcome);
    }

    [Theory]
    [InlineData(ComErrorTokens.OpenInReadingPane, "open_in_reading_pane", "press Discard there, or Pop Out")]
    [InlineData(ComErrorTokens.WindowsNotRead + ":COMException 0x80004005", "windows_not_read", "did not say which mail it shows (COMException 0x80004005)")]
    public void ADiscardOfADraftTheUserMayBeWritingIn_SaysWhatToAskThem(string token, string reason, string said)
    {
        using MailService service = Service();
        _ = service.NewDraft(Own, "bob@example.com", null, "The plan", "Hello");
        _refusal = token;

        DraftRefusedException refusal = Assert.Throws<DraftRefusedException>(() => service.DiscardDraft(DraftId));

        Assert.Equal(reason, refusal.Reason);
        Assert.Contains(said, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was deleted", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, refusal.Answer.Outcome);
    }

    private DraftOutcomeBase Call(string tool, string? to = null, string? cc = null, string? bcc = null, string body = "Hello", string? subject = "The plan")
    {
        using MailService service = Service();
        return tool switch
        {
            "new_draft" => service.NewDraft(Own, to ?? "bob@example.com", cc, subject, body, bcc: bcc),
            "forward_draft" => service.ForwardDraft(DraftId, body, to ?? "bob@example.com", cc: cc, bcc: bcc, subject: subject),
            "update_draft" => service.UpdateDraft(DraftId, body: body, subject: subject, to: to, cc: cc, bcc: bcc),
            _ => service.ReplyDraft(DraftId, body, replyAll: tool == "replyall_draft", cc: cc, bcc: bcc, subject: subject),
        };
    }

    private IEnumerable<string> List(string argument) => Assert.IsAssignableFrom<IEnumerable<string>>(_asked[argument]);

    private MailService Service() => new(new DirectGateway(ForwardingSession.Create(Answer, defaultsForTheRest: true)));

    private object? Answer(MethodInfo method, object?[]? args)
    {
        switch (method.Name)
        {
            case nameof(IOutlookSession.GetStoreDetails):
                return TestFolders.WithRoots([]);
            case nameof(IOutlookSession.SnapshotAttachmentsById):
                args![^1] = true;
                return Array.Empty<ComAttachmentInfo>();
            case nameof(IOutlookSession.TryGetMailInfo):
                return Draft();
            case nameof(IOutlookSession.TryCreateNewDraft):
            case nameof(IOutlookSession.TryCreateDerivedDraft):
            case nameof(IOutlookSession.TryUpdateDraft):
            case nameof(IOutlookSession.TryDiscardDraft):
                foreach ((ParameterInfo parameter, object? value) in method.GetParameters().Zip(args!))
                {
                    _asked[parameter.Name!] = value;
                }

                if (_refusal != null)
                {
                    ProxyArgs.SetOut(method, args, "error", _refusal);
                    return null;
                }

                return method.Name == nameof(IOutlookSession.TryUpdateDraft)
                    ? new ComDraftUpdateResult(
                        Draft(), ["body"], [], [], attachmentsAdded: [], attachmentsRemoved: [], attachmentsFailed: [], false, false, false, null, false,
                        null, null, windowsNotRead: _windowsNotRead, linkedPictures: _linkedPictures)
                    : new ComDraftCreateResult(Draft(), true, false, false, null, false, linkedPictures: _linkedPictures);
            default:
                return null;
        }
    }

    private ComDraftInfo Draft() => new(
        DraftId, "Work", "store-work", "Drafts", "folder-drafts", "The plan", Own, null, "conv-1", _recipients);
}
