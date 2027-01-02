// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The two ways a mail goes out through <c>send</c>, and what keeps a repeated call from sending a mail twice. A user who said
/// up front that a mail may go out without being asked is not stopped by anything mechanical.
/// <list type="bullet">
/// <item>The user has not said so up front: the first call sends nothing and shows what would go out, with a
/// confirm code; the call with the code sends. The code has no clock and fits the draft as it is.</item>
/// <item>The user has: one call with the user's own words in <c>user_direction</c> sends, and the audit log
/// keeps the words.</item>
/// <item>A call repeated after the mail went out - by an app that never got the answer - sends nothing and
/// says so: the audit log's <c>send</c> line, the draft reading as sent or waiting in the Outbox, or the
/// draft gone after a send was handed to Outlook.</item>
/// </list>
/// <para>
/// No Outlook: a stand-in session holds one draft. The service writes and reads this test process's throwaway audit
/// log (<c>AuditIsolation</c>), so each test works on a draft EntryID of its own and reads back only the lines that name it.
/// </para>
/// </summary>
public sealed class SendWaysTests
{
    private const string UserWords = "Send it yourself when it is done, don't ask me.";

    public SendWaysTests()
    {
        Assert.True(AuditLog.IsRedirected, "this test process was never redirected, so these tests would write the real audit log");
    }

    // ---------------------------------------------------------------- a draft Outlook does not give whole

    /// <summary>The member Outlook refuses, what of a list (0 is its count), and how the refusal names the part.</summary>
    public static TheoryData<string, int, string> UnreadParts => new()
    {
        { nameof(FakeOutlookItem.Recipients), 2, "did not give all the recipients of this draft" },
        { nameof(FakeOutlookItem.Recipients), 0, "did not give all the recipients of this draft" },
        { nameof(FakeOutlookItem.Attachments), 1, "did not give all the attachments of this draft" },
        { nameof(FakeOutlookItem.Attachments), 0, "did not give all the attachments of this draft" },
        { nameof(FakeOutlookItem.Subject), 0, "did not give the subject of this draft" },
        { nameof(FakeOutlookItem.Body), 0, "did not give the text of this draft" },
        { nameof(FakeOutlookItem.HTMLBody), 0, "did not give the text of this draft" },
    };

    [Theory]
    [MemberData(nameof(UnreadParts))]
    public void ADraftOutlookDoesNotGiveWhole_IsNeitherShownNorSent(string member, int refused, string part)
    {
        Draft draft = new Draft();
        draft.Item = Unread(draft.EntryId, member, refused, onlyOnRead: 0);
        using MailService service = draft.Service();

        // The preview, a code, and the user's words given up front: the same answer to all three.
        foreach ((string? code, string? words) in new (string?, string?)[] { (null, null), ("SEND-0000", null), (null, UserWords) })
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(
                () => service.Send(draft.EntryId, code, userDirection: words));

            Assert.Equal("draft_not_read_whole", refusal.Reason);
            Assert.Contains(part, refusal.Message, StringComparison.Ordinal);
            Assert.Contains("nothing was sent", refusal.Message, StringComparison.Ordinal);
            Assert.Contains("call send again", refusal.Message, StringComparison.Ordinal);
            Assert.Contains("look at the draft in Outlook", refusal.Message, StringComparison.Ordinal);
        }

        Assert.Equal(0, draft.SendCalls);
        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        Assert.Equal(3, lines.Count);
        Assert.All(lines, line => Assert.Contains("reason=\"draft_not_read_whole\"", line, StringComparison.Ordinal));
    }

    [Theory]
    [MemberData(nameof(UnreadParts))]
    public void ADraftThatReadsWholeAtFirst_AndNotAtTheSend_IsNotSent_AndTheNextCallSendsItOnce(string member, int refused, string part)
    {
        // Allowed up front, so the first read is the check and the second is the one right before Send().
        Draft draft = new Draft();
        draft.Item = Unread(draft.EntryId, member, refused, onlyOnRead: 2);
        using MailService service = draft.Service();

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal("draft_not_read_whole", refusal.Reason);
        Assert.Contains(part, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(1, draft.SendCalls);
        Assert.Empty(draft.SentWithHash);

        SendOutcome sent = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal("sent", sent.Status);
        Assert.Equal(3, sent.Recipients!.Count);
        Assert.Single(draft.SentWithHash);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void ADraftWithNoSubjectAndNoText_IsNoRefusal_ItIsShownAsItIs(string? nothing)
    {
        Draft draft = new Draft();
        draft.Item = new FakeOutlookItem { EntryID = draft.EntryId, Subject = nothing, Body = nothing, HTMLBody = nothing };
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.Equal("confirmation_required", preview.Status);
        Assert.Equal(nothing, preview.Subject);
        Assert.Equal(string.Empty, preview.Body);
    }

    [Fact]
    public void SeveralPartsNotGiven_AreAllNamed()
    {
        ComSendableDraftState state = new ComSendableDraftState(
            "id", null, null, null, null, false, null, null, Array.Empty<ComRecipientInfo>(),
            recipientsComplete: false, attachmentsComplete: false, subjectRead: false, textRead: false);

        Assert.Equal("the subject and the text and all the recipients and all the attachments", state.UnreadPart());
    }

    private static FakeOutlookItem Unread(string entryId, string member, int refused, int onlyOnRead)
    {
        FakeOutlookList people = FakeOutlookList.Of(
            new FakeOutlookRecipient("Ann", "ann@example.com"),
            new FakeOutlookRecipient("Bob", "bob@example.com"),
            new FakeOutlookRecipient("Cor", "cor@example.com", type: 3));
        FakeOutlookList files = FakeOutlookList.Of(new FakeOutlookAttachment("order.pdf", new byte[1234]));
        return new FakeOutlookItem
        {
            EntryID = entryId,
            Refuses = member,
            OnlyOnRead = onlyOnRead,
            Recipients = member == nameof(FakeOutlookItem.Recipients) ? people.Refusing(refused, onlyOnRead) : people,
            Attachments = member == nameof(FakeOutlookItem.Attachments) ? files.Refusing(refused, onlyOnRead) : files,
        };
    }

    // ---------------------------------------------------------------- way 1: the preview, then the code

    [Fact]
    public void ThePreview_SendsNothing_AndShowsTheRecipientsTheSubjectTheTextAndTheFiles()
    {
        Draft draft = new Draft { Attachments = new[] { new ComAttachmentInfo(1, "order.pdf", 1234) } };
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.Equal("confirmation_required", preview.Status);
        Assert.False(preview.Sent);
        Assert.Equal(SendApproval.CodeFor(draft.EntryId, draft.Hash()), preview.ConfirmToken);
        Assert.Equal(draft.Subject, preview.Subject);
        Assert.Equal("supplier@example.com", Assert.Single(preview.Recipients!).Address);
        Assert.Equal(draft.Body, preview.Body);
        Assert.Equal(draft.Body.Length, preview.BodyTotalChars);
        Assert.Null(preview.BodyTruncated);
        Assert.Equal("order.pdf", Assert.Single(preview.Attachments!).FileName);
        Assert.Null(preview.UserDirection);

        // The steering on the answer itself: ask, unless the user already said not to; then the code.
        Assert.StartsWith("NOT SENT.", preview.Warning, StringComparison.Ordinal);
        Assert.Contains("Unless the user has already told you to send without asking", preview.Warning, StringComparison.Ordinal);
        Assert.Contains("show them the account it goes out from, the recipients, the subject, the text below and any attachments by name", preview.Warning, StringComparison.Ordinal);
        Assert.Contains("confirm_token", preview.Warning, StringComparison.Ordinal);
        Assert.Contains("no time limit", preview.Warning, StringComparison.Ordinal);

        // A preview never points the model at the other way: words it would invent are no direction.
        Assert.DoesNotContain("user_direction", preview.Warning, StringComparison.Ordinal);

        Assert.Equal(0, draft.SendCalls);
        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        Assert.Contains(lines, l => l.Contains(" op=send_token_issued ", StringComparison.Ordinal)
            && l.Contains("token=\"" + preview.ConfirmToken + "\"", StringComparison.Ordinal));
        Assert.DoesNotContain(lines, l => l.Contains(" op=send_started ", StringComparison.Ordinal));
    }

    [Fact]
    public void ThePreview_OfALongMail_ShowsItsStart_AndSaysWhereTheRestIs()
    {
        Draft draft = new Draft { Body = new string('x', 5_000) };
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.True(preview.Body!.Length <= 4_000, "the preview shows " + preview.Body.Length + " characters of the text");
        Assert.Equal(5_000, preview.BodyTotalChars);
        Assert.True(preview.BodyTruncated);
        Assert.Contains("only the start of the mail", preview.Warning, StringComparison.Ordinal);
        Assert.Equal(0, draft.SendCalls);
    }

    /// <summary>The user says yes to the start and the rest together, so both are of the mail the code is for.</summary>
    [Fact]
    public void TheRestOfALongMail_IsOfTheMailThePreviewShows_AndNotOfAnEarlierRead()
    {
        Draft draft = new Draft { Body = new string('x', 4_500) + " We pay 120." };
        using MailService service = draft.Service();
        _ = service.Read(draft.EntryId, maxBodyChars: 100);

        // Another program changed the end, and this server does not hear of it.
        draft.Body = new string('x', 4_500) + " We pay 210.";
        SendOutcome preview = service.Send(draft.EntryId);
        ReadOutcome rest = service.Read(draft.EntryId, bodyOffset: preview.Body!.Length);

        Assert.Equal(draft.Body, preview.Body + rest.Body);
    }

    /// <summary>read stops at the same number, so the rest of them stand nowhere but in the draft itself.</summary>
    [Theory]
    [InlineData("recipients")]
    [InlineData("files")]
    public void MoreThanAPreviewShows_IsForTheUserToLookAtInTheDraft(string what)
    {
        Draft draft = new Draft
        {
            Recipients = Enumerable.Range(1, what == "recipients" ? 101 : 1).Select(i => new ComRecipientInfo("bcc", "R" + i, "r" + i + "@example.com")).ToList(),
            Attachments = Enumerable.Range(1, what == "files" ? 101 : 0).Select(i => new ComAttachmentInfo(i, "f" + i + ".pdf", 1)).ToList(),
        };
        using MailService service = draft.Service();

        Assert.Contains("open_in_outlook", service.Send(draft.EntryId).Warning, StringComparison.Ordinal);

        draft.Recipients = draft.Recipients.Take(100).ToList();
        draft.Attachments = draft.Attachments!.Take(100).ToList();
        Assert.DoesNotContain("open_in_outlook", service.Send(draft.EntryId).Warning, StringComparison.Ordinal);
    }

    [Fact]
    public void TheCode_Sends_AfterTheUserSaidYes_AndTheAuditLogSaysHowItWasApproved()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);
        SendOutcome sent = service.Send(draft.EntryId, preview.ConfirmToken);

        Assert.Equal("sent", sent.Status);
        Assert.True(sent.Sent);
        Assert.True(sent.AccountVerified);
        Assert.Null(sent.UserDirection);
        Assert.Equal(new[] { draft.Hash() }, draft.SentWithHash);

        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        int started = AuditLines.IndexOf(lines, " op=send_started ", "approvedBy=\"confirm_token\"");
        int done = AuditLines.IndexOf(lines, " op=send ", "approvedBy=\"confirm_token\"");
        Assert.True(started >= 0, "no send_started line says the code approved the send");
        Assert.True(done > started, "the send line must follow its send_started line");
        Assert.DoesNotContain(lines, l => l.Contains("userDirection=", StringComparison.Ordinal));
    }

    [Fact]
    public void TheCode_HasNoClock_AndStillFitsAfterTheServerRestarted()
    {
        // The code is the draft's fingerprint, so nothing is held between the calls: a second service, the server after a restart, takes the
        // code the first one gave. That no time runs out is held by T2/LiveSendTests, which waits more than two minutes.
        Draft draft = new Draft();
        string code;
        using (MailService before = draft.Service())
        {
            code = before.Send(draft.EntryId).ConfirmToken!;
        }

        using MailService after = draft.Service();
        SendOutcome sent = after.Send(draft.EntryId, code);

        Assert.Equal("sent", sent.Status);
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public void ACodeGivenBeforeTheDraftChanged_IsRefused_SendsNothing_AndAsksForANewPreview()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;

        draft.Body += " And one more line the user has not seen.";
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, code));

        Assert.Equal("draft_changed", refusal.Reason);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Call send again without confirm_token, and with sent_on_behalf_of", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("user_direction", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(0, draft.SendCalls);

        // The new preview shows the change, with a code that fits it.
        SendOutcome again = service.Send(draft.EntryId);
        Assert.EndsWith("has not seen.", again.Body, StringComparison.Ordinal);
        Assert.NotEqual(code, again.ConfirmToken);
        Assert.Equal("sent", service.Send(draft.EntryId, again.ConfirmToken).Status);
    }

    /// <summary>
    /// The assistant's draft stands open, the person corrects it there without saving and says "send it". The correction goes out, and the
    /// preview says that the text holds one.
    /// </summary>
    [Fact]
    public void WhatTheUserTypedInTheOpenDraft_IsInThePreview_AndTheMail()
    {
        Draft draft = new Draft { TypedInItsWindow = "Dear supplier,\r\nplease confirm the order by Friday." };
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.EndsWith("by Friday.", preview.Body, StringComparison.Ordinal);
        Assert.StartsWith("NOT SENT.", preview.Warning, StringComparison.Ordinal);
        Assert.Contains(MailService.WindowHeldChanges, preview.Warning, StringComparison.Ordinal);
        Assert.Contains(AuditLines.Of(draft.EntryId), l => l.Contains(" op=draft_window_saved ", StringComparison.Ordinal));

        // A correction after the preview is the same as any other change: a new preview.
        draft.TypedInItsWindow = "Dear supplier,\r\nplease confirm the order by Monday.";
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, preview.ConfirmToken));
        Assert.Equal("draft_changed", refusal.Reason);

        // Nothing was sent, and yet something changed: what stood unsaved in the window is saved.
        Assert.StartsWith(MailService.WindowHeldChanges, refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(0, draft.SendCalls);

        preview = service.Send(draft.EntryId);
        Assert.EndsWith("by Monday.", preview.Body, StringComparison.Ordinal);
        Assert.DoesNotContain(MailService.WindowHeldChanges, preview.Warning, StringComparison.Ordinal);
        SendOutcome sent = service.Send(draft.EntryId, preview.ConfirmToken);
        Assert.Equal(("sent", null), (sent.Status, sent.Warning));
        Assert.Equal(new[] { draft.Hash() }, draft.SentWithHash);
    }

    /// <summary>Told to send without asking, the assistant sends what stands in the window, and hears that it was not what it wrote.</summary>
    [Fact]
    public void TheUsersWords_SendWhatStandsInTheOpenWindow_AndTheAnswerSaysSo()
    {
        Draft draft = new Draft { TypedInItsWindow = "Dear supplier,\r\nplease confirm the order by Friday." };
        using MailService service = draft.Service();

        SendOutcome sent = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal("sent", sent.Status);
        Assert.EndsWith("by Friday.", draft.Body, StringComparison.Ordinal);
        Assert.Equal(new[] { draft.Hash() }, draft.SentWithHash);
        Assert.StartsWith(MailService.WindowHeldChanges, sent.Warning, StringComparison.Ordinal);
    }

    [Fact]
    public void WhatWasSavedInTheWindow_IsSaidToo_WhenTheSendIsHeldBack()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items", TypedInItsWindow = "Dear supplier,\r\nplease confirm the order by Friday." };
        using MailService service = draft.Service();

        HeldBackException held = Assert.Throws<HeldBackException>(() => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Contains(" " + MailService.WindowHeldChanges, held.Message, StringComparison.Ordinal);
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: HeldBackAnswer.CodeIn(held.Message)).Status);
    }

    /// <summary>
    /// The same words with another layout are a change that was not saved too, and it is said. No comparison can tell the two apart: Outlook
    /// gives the window's text also of a draft that is opened by its id, so it reads the same before the save and after it.
    /// </summary>
    [Fact]
    public void AWindowThatHeldTheSameWords_WasSavedToo_AndThatIsSaid()
    {
        Draft draft = new Draft();
        draft.TypedInItsWindow = draft.Body.Replace("\r\n", "\r\n\r\n", StringComparison.Ordinal);
        using MailService service = draft.Service();

        Assert.Contains(MailService.WindowHeldChanges, service.Send(draft.EntryId).Warning, StringComparison.Ordinal);
    }

    [Fact]
    public void ADraftWithNothingUnsaved_IsNotCalledChanged()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        Assert.DoesNotContain(MailService.WindowHeldChanges, service.Send(draft.EntryId).Warning, StringComparison.Ordinal);
        Assert.Null(service.Send(draft.EntryId, userDirection: UserWords).Warning);
    }

    /// <summary>What Outlook would not save is not what would go out, in the preview and in the moment before the send.</summary>
    [Fact]
    public void AWindowOutlookWouldNotSave_StopsTheSend_WithTheReasonAndWhatToDo()
    {
        Draft draft = new Draft { TypedInItsWindow = "Another text", OfItsWindow = ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, "COMException 0x80004005") };
        using MailService service = draft.Service();
        Draft sending = new Draft { SendRefusal = ComErrorTokens.With(ComErrorTokens.OpenWindowNotSaved, "COMException 0x80004005") };
        using MailService sendingService = sending.Service();

        foreach (Func<SendOutcome> call in new Func<SendOutcome>[]
        {
            () => service.Send(draft.EntryId),
            () => service.Send(draft.EntryId, userDirection: UserWords),
            () => sendingService.Send(sending.EntryId, userDirection: UserWords),
        })
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(call);
            Assert.Equal("open_window_not_saved", refusal.Reason);
            Assert.Contains("COMException 0x80004005", refusal.Message, StringComparison.Ordinal);
            Assert.Contains("nothing was sent", refusal.Message, StringComparison.Ordinal);
            Assert.Contains("Ctrl+S", refusal.Message, StringComparison.Ordinal);
        }

        Assert.Equal(0, draft.SendCalls);
    }

    // ---------------------------------------------------------------- a code stands for what its preview said

    /// <summary>
    /// A draft keeps its id in the Deleted Items of a data file, so the code of a preview from before would still fit it. That
    /// preview said nothing of it.
    /// </summary>
    [Fact]
    public void ADraftThrownAwayAfterItsPreview_NeedsAPreviewThatSaysSo()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;
        draft.ThrownAwayIn = "Deleted Items";

        Assert.Equal("draft_changed", Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, code)).Reason);
        Assert.Equal(0, draft.SendCalls);

        SendOutcome again = service.Send(draft.EntryId);
        Assert.Contains("lies in Deleted Items", again.Warning, StringComparison.Ordinal);
        Assert.Equal("sent", service.Send(draft.EntryId, again.ConfirmToken).Status);
    }

    [Fact]
    public void AWindowThatStoppedAnsweringAfterThePreview_NeedsAPreviewThatSaysSo()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;
        draft.OfItsWindow = ComErrorTokens.With(ComErrorTokens.WindowsNotRead, "COMException 0x80004005");

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, code));

        Assert.Equal("windows_not_read", refusal.Reason);
        Assert.Contains("did not say which mail it shows (COMException 0x80004005)", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("the same call again", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("without confirm_token", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(0, draft.SendCalls);

        // It answers again, so nothing stands between the yes and the mail any more.
        draft.OfItsWindow = null;
        Assert.Equal("sent", service.Send(draft.EntryId, code).Status);
    }

    /// <summary>
    /// Who said yes in spite of a warning said yes to the mail without it too. The user takes the draft out of Deleted Items or
    /// closes the window, as the preview suggests, and is not asked a second time for it.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AWarningThatIsOverAfterTheYes_AsksForNothingNew(bool byWords)
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items", OfItsWindow = ComErrorTokens.With(ComErrorTokens.WindowsNotRead, "COMException 0x80004005") };
        using MailService service = draft.Service();
        string code = byWords ? HeldBack(service, draft) : service.Send(draft.EntryId).ConfirmToken!;

        // One of the two is over.
        draft.OfItsWindow = null;
        draft.SendThrows = () => NotReadyFailures.Create(nameof(OutlookBusyException));
        Assert.Throws<OutlookBusyException>(() => Send());

        // And the other.
        draft.ThrownAwayIn = null;
        draft.SendThrows = null;
        Assert.Equal("sent", Send().Status);

        SendOutcome Send() => byWords ? service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code) : service.Send(draft.EntryId, code);
    }

    [Fact]
    public void AnotherDraftsCode_IsRefused_AndSendsNothing()
    {
        Draft draft = new Draft();
        Draft other = new Draft();
        using MailService service = draft.Service();

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => service.Send(draft.EntryId, SendApproval.CodeFor(other.EntryId, other.Hash())));

        Assert.Equal("wrong_confirm_token", refusal.Reason);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("user_direction", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(0, draft.SendCalls);
    }

    [Fact]
    public void ACodeThatNoLongerFits_WithoutTheUsersWords_IsStillRefused_AndNothingIsStarted()
    {
        // The other half of the rule below: alone, a code is the user's yes, and a yes to other content
        // sends nothing. No send_started line is written, so no later call reads a send that may have gone.
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;
        draft.Subject = "Order 4712";

        SendRefusedException stale = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, code));
        SendRefusedException madeUp = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, "confirm-made-up"));

        Assert.Equal("draft_changed", stale.Reason);
        Assert.Equal("wrong_confirm_token", madeUp.Reason);
        Assert.Equal(0, draft.SendCalls);
        Assert.DoesNotContain(AuditLines.Of(draft.EntryId), l => l.Contains(" op=send_started ", StringComparison.Ordinal));
    }

    [Fact]
    public void TheUsersWords_BesideACodeGivenBeforeTheDraftChanged_Send_AndBothLinesSayTheCodeWasSetAside()
    {
        // Once the user's words are given they decide, and a code beside them that does not fit the draft any more does not stop the mail. The
        // draft goes out as it is now, and the audit log stays true: the words approved it, and the code was set aside because the draft had
        // changed.
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;
        draft.Subject = "Order 4712";

        SendOutcome sent = service.Send(draft.EntryId, code, userDirection: UserWords);

        Assert.Equal("sent", sent.Status);
        Assert.True(sent.Sent);
        Assert.Equal(UserWords, sent.UserDirection);
        Assert.Equal("draft_changed", sent.ConfirmTokenIgnored);
        Assert.Equal(new[] { draft.Hash() }, draft.SentWithHash);

        AssertBothLinesSayTheWordsApproved(draft.EntryId, "draft_changed");
    }

    [Fact]
    public void TheUsersWords_BesideAMadeUpCode_Send_AndBothLinesSayTheCodeWasSetAside()
    {
        Draft draft = new Draft();
        Draft other = new Draft();
        using MailService service = draft.Service();

        SendOutcome madeUp = service.Send(draft.EntryId, "confirm-made-up", userDirection: UserWords);

        Assert.Equal("sent", madeUp.Status);
        Assert.Equal("wrong_confirm_token", madeUp.ConfirmTokenIgnored);
        Assert.Equal(1, draft.SendCalls);
        AssertBothLinesSayTheWordsApproved(draft.EntryId, "wrong_confirm_token");

        // Another draft's code is not a code for this one either.
        using MailService forOther = other.Service();
        SendOutcome othersCode = forOther.Send(other.EntryId, SendApproval.CodeFor(draft.EntryId, draft.Hash()), userDirection: UserWords);
        Assert.Equal("sent", othersCode.Status);
        Assert.Equal("wrong_confirm_token", othersCode.ConfirmTokenIgnored);
        AssertBothLinesSayTheWordsApproved(other.EntryId, "wrong_confirm_token");
    }

    // ---------------------------------------------------------------- what goes out beside the text

    [Fact]
    public void ThePreview_NamesWhatIsEasilyPassedOver_EachInItsFieldAndInWords()
    {
        DateTime later = DateTime.UtcNow.Date.AddYears(1).AddHours(9);
        Draft draft = new Draft
        {
            Attachments = new[] { new ComAttachmentInfo(1, "order.pdf", 1234) },
            Recipients = new[] { new ComRecipientInfo("to", "Supplier", "supplier@example.com"), new ComRecipientInfo("cc", "The team", null) },
            LinkedPictures = 1,
            Delivery = new ComDraftDelivery("The board", new[] { "Bob <bob@example.com>" }, later, true, true, 2, new[] { "its sensitivity" }),
        };
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.Equal(("The board", later, "high"), (preview.SentOnBehalfOf, preview.DeliverAfterUtc, preview.Importance));
        Assert.Equal((true, true), (preview.ReadReceiptRequested, preview.DeliveryReceiptRequested));
        Assert.Equal(["Bob <bob@example.com>"], preview.ReplyTo);
        Assert.Equal(["The team"], preview.UnresolvedRecipients);
        string told = preview.Warning![(MailService.SendPreviewWarning + MailService.SendPreviewAlsoTell).Length..];
        Assert.Equal(
            "One file goes with it. " + MailService.DescribeLinkedPictures(1) + " Outlook gives no address for The team: it looks that up while it sends, so who gets the mail is not certain. "
            + "Ask which address is meant, and put it in with update_draft. It goes out on behalf of The board. The answers go to "
            + "Bob <bob@example.com>, not to the sender. It is not delivered before " + later.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture)
            + " 09:00:00 UTC: until then Outlook keeps it in the Outbox. It asks the recipients for a read receipt. It asks for a delivery "
            + "receipt. It is marked as of high importance. Outlook did not say its sensitivity: the user can see that in the draft itself.",
            told);
    }

    [Fact]
    public void APlainDraft_HasNoneOfThoseFields_AndNoWordsAboutThem()
    {
        Draft draft = new Draft { Delivery = new ComDraftDelivery(importance: 1, deliverAfterUtc: DateTime.UtcNow.AddHours(-1)) };
        using MailService service = draft.Service();

        foreach (SendOutcome answer in new[] { service.Send(draft.EntryId), service.Send(draft.EntryId, userDirection: UserWords) })
        {
            Assert.Equal((null, null, null), (answer.SentOnBehalfOf, answer.ReplyTo, answer.DeliverAfterUtc));
            Assert.Equal((null, null, null, null), (answer.ReadReceiptRequested, answer.DeliveryReceiptRequested, answer.Importance, answer.UnresolvedRecipients));
            Assert.DoesNotContain(MailService.SendPreviewAlsoTell, answer.Warning ?? string.Empty, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void AMailWithADeliveryTime_IsSaidToWait_AfterItsSendAndInARepeat()
    {
        DateTime later = DateTime.UtcNow.Date.AddYears(1);
        Draft draft = new Draft { Delivery = new ComDraftDelivery(deliverAfterUtc: later) };
        using MailService service = draft.Service();

        SendOutcome sent = service.Send(draft.EntryId, userDirection: UserWords);
        SendOutcome repeat = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal((later, later), (sent.DeliverAfterUtc, repeat.DeliverAfterUtc));
        Assert.All(new[] { sent, repeat }, answer => Assert.Contains("nobody has it before that", answer.Warning, StringComparison.Ordinal));
    }

    /// <summary>
    /// What a user who said "send it" may not have meant is said once, and the same call with the code goes through. The preview
    /// says the same, and then its own code sends.
    /// </summary>
    [Theory]
    [InlineData("several_accounts", "it goes out from me@example.com, and not from second@example.com")]
    [InlineData("another_account_in_from", "names second@example.com")]
    [InlineData("windows_not_read", "did not say which mail it shows (COMException 0x80004005)")]
    public void WhatTheUserMayNotHaveMeant_HoldsTheirWordsBackOnce_AndIsInThePreview(string reason, string said)
    {
        Draft Make() => new Draft
        {
            OtherAccounts = reason == "several_accounts" ? ["second@example.com"] : [],
            AccountInFrom = reason == "another_account_in_from" ? "second@example.com" : null,
            OfItsWindow = reason == "windows_not_read" ? ComErrorTokens.With(ComErrorTokens.WindowsNotRead, "COMException 0x80004005") : null,
        };

        Draft byWords = Make();
        using MailService service = byWords.Service();
        HeldBackException held = Assert.Throws<HeldBackException>(() => service.Send(byWords.EntryId, userDirection: UserWords));
        Assert.Contains(said, held.Message, StringComparison.Ordinal);
        Assert.Contains("reason=\"" + reason + "\"", Assert.Single(AuditLines.Of(byWords.EntryId)), StringComparison.Ordinal);
        Assert.Equal(0, byWords.SendCalls);
        Assert.Equal("sent", service.Send(byWords.EntryId, userDirection: UserWords, heldBackCode: HeldBackAnswer.CodeIn(held.Message)).Status);

        Draft byCode = Make();
        using MailService second = byCode.Service();
        SendOutcome preview = second.Send(byCode.EntryId);
        Assert.Contains(said, preview.Warning, StringComparison.Ordinal);
        Assert.Equal("sent", second.Send(byCode.EntryId, preview.ConfirmToken).Status);
    }

    [Fact]
    public void ADraftInTheReadingPane_IsNotSent_AndTheUserIsToldWhereTheyCan()
    {
        Draft draft = new Draft { OfItsWindow = ComErrorTokens.OpenInReadingPane };
        Draft sending = new Draft { SendRefusal = ComErrorTokens.OpenInReadingPane };
        using MailService service = draft.Service();
        using MailService sendingService = sending.Service();

        foreach (Func<SendOutcome> call in new Func<SendOutcome>[]
        {
            () => service.Send(draft.EntryId), () => service.Send(draft.EntryId, userDirection: UserWords), () => sendingService.Send(sending.EntryId, userDirection: UserWords),
        })
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(call);
            Assert.Equal("open_in_reading_pane", refusal.Reason);
            Assert.Contains("press Send there, or Pop Out", refusal.Message, StringComparison.Ordinal);
        }
    }

    // ---------------------------------------------------------------- way 2: the user's own words

    [Fact]
    public void TheUsersWords_SendInOneCall_AndTheAuditLogKeepsThem()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        SendOutcome sent = service.Send(draft.EntryId, userDirection: "  " + UserWords + "\r\n");

        Assert.Equal("sent", sent.Status);
        Assert.True(sent.Sent);
        Assert.Equal(UserWords, sent.UserDirection);
        Assert.Equal(new[] { draft.Hash() }, draft.SentWithHash);

        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        string words = "userDirection=\"" + UserWords + "\"";
        Assert.DoesNotContain(lines, l => l.Contains(" op=send_token_issued ", StringComparison.Ordinal));
        int started = AuditLines.IndexOf(lines, " op=send_started ", "approvedBy=\"user_direction\"");
        Assert.True(started >= 0, "no send_started line says the user's words approved the send");
        Assert.Contains(words, lines[started], StringComparison.Ordinal);
        int done = AuditLines.IndexOf(lines, " op=send ", words);
        Assert.True(done > started, "the send line must carry the words and follow its send_started line");
    }

    [Fact]
    public void TheUsersWords_WithTheCode_AreLoggedAsBoth()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();
        string code = service.Send(draft.EntryId).ConfirmToken!;

        SendOutcome sent = service.Send(draft.EntryId, code, userDirection: UserWords);
        Assert.Equal("sent", sent.Status);
        Assert.Null(sent.ConfirmTokenIgnored);

        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        Assert.True(
            AuditLines.IndexOf(lines, " op=send_started ", "approvedBy=\"confirm_token+user_direction\"") >= 0,
            "the send_started line must say both approved it");
        Assert.DoesNotContain(lines, l => l.Contains("confirmTokenIgnored=", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("\r\n\t")]
    public void BlankWords_AreNoDirection_SoTheCallOnlyShowsTheMail(string words)
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        SendOutcome outcome = service.Send(draft.EntryId, userDirection: words);

        Assert.Equal("confirmation_required", outcome.Status);
        Assert.False(outcome.Sent);
        Assert.Equal(0, draft.SendCalls);
    }

    [Fact]
    public void TheUsersWords_DoNotSkipTheChecksThatProtectTheMail()
    {
        // An item already sent, a draft no account sends from, and the COM layer's own check of the sender are refused with the words as
        // without them.
        Draft sentAlready = new Draft { ReadsSent = true };
        using (MailService service = sentAlready.Service())
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(
                () => service.Send(sentAlready.EntryId, userDirection: UserWords));
            Assert.Equal("not_an_unsent_draft", refusal.Reason);
        }

        Draft noAccount = new Draft { Account = null };
        using (MailService service = noAccount.Service())
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(
                () => service.Send(noAccount.EntryId, userDirection: UserWords));
            Assert.Equal("no_sending_account", refusal.Reason);
        }

        Draft wrongIdentity = new Draft { SendRefusal = "SendIdentityVerificationFailed" };
        using (MailService service = wrongIdentity.Service())
        {
            SendRefusedException refusal = Assert.Throws<SendRefusedException>(
                () => service.Send(wrongIdentity.EntryId, userDirection: UserWords));
            Assert.Equal("identity_verification_failed", refusal.Reason);
        }

        Assert.Equal(0, sentAlready.SendCalls + noAccount.SendCalls);
    }

    // ---------------------------------------------------------------- a repeated call sends nothing twice

    [Fact]
    public void ARepeat_AfterTheMailWentOut_SendsNothing_EvenWhileTheDraftStillReadsUnsent()
    {
        // The audit log's send line settles it, whatever the item reads at that moment: the stand-in goes on
        // reading the draft as unsent after the send, the case a repeat right after Send() could meet.
        Draft draft = new Draft();
        using MailService service = draft.Service();
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords).Status);

        SendOutcome repeat = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal("already_sent", repeat.Status);
        Assert.True(repeat.Sent);
        Assert.NotNull(repeat.SentAtUtc);

        // Outlook is not asked: the mail can wait in the Outbox, and a program that opens it there can keep it from being sent.
        Assert.Equal(1, draft.Reads);
        Assert.Equal(("Work", "me@example.com", draft.Subject), (repeat.Store, repeat.Account, repeat.Subject));
        Assert.Equal("supplier@example.com", Assert.Single(repeat.Recipients!).Address);
        Assert.StartsWith("ALREADY SENT", repeat.Warning, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent by this call", repeat.Warning, StringComparison.Ordinal);
        Assert.Contains("Do not write or send the mail again", repeat.Warning, StringComparison.Ordinal);
        Assert.Equal(1, draft.SendCalls);

        // A send by code is answered the same, repeated with the code or without.
        Draft byCode = new Draft();
        using MailService second = byCode.Service();
        string code = second.Send(byCode.EntryId).ConfirmToken!;
        Assert.Equal("sent", second.Send(byCode.EntryId, code).Status);
        Assert.Equal("already_sent", second.Send(byCode.EntryId, code).Status);
        Assert.Equal("already_sent", second.Send(byCode.EntryId).Status);
        Assert.Equal(1, byCode.SendCalls);
    }

    /// <summary>Two AI apps, each with a server of its own, can have the same draft and the same yes.</summary>
    [Fact]
    public void TwoCallsAtOnce_SendTheMailOnce()
    {
        Draft draft = new Draft();
        using MailService first = draft.Service();
        using MailService second = draft.Service();
        string code = first.Send(draft.EntryId).ConfirmToken!;
        Exception? beside = null;
        draft.WhileSending = () =>
        {
            draft.WhileSending = null;
            beside = Threads.Another(() => Record.Exception(() => second.Send(draft.EntryId, code)));
        };

        Assert.Equal("sent", first.Send(draft.EntryId, code).Status);

        SendRefusedException refusal = Assert.IsType<SendRefusedException>(beside);
        Assert.Equal("being_sent", refusal.Reason);
        Assert.Contains("sent nothing", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("the SAME id", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(1, draft.SendCalls);
        Assert.Equal(("already_sent", 1), (second.Send(draft.EntryId, code).Status, draft.SendCalls));
    }

    /// <summary>The draft goes on reading as unsent for a moment, so the record is looked at once more when the other call is over.</summary>
    [Fact]
    public void ACallThatLookedBeforeAnotherOneSent_SendsNothing()
    {
        Draft draft = new Draft();
        using MailService first = draft.Service();
        using MailService second = draft.Service();
        draft.WhileRead = () =>
        {
            draft.WhileRead = null;
            Assert.Equal("sent", Threads.Another(() => first.Send(draft.EntryId, userDirection: UserWords)).Status);
        };

        SendOutcome late = second.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal(("already_sent", 1), (late.Status, draft.SendCalls));
    }

    /// <summary>This server knows what it sent itself, also where the line of it is not in the log.</summary>
    [Fact]
    public void ARepeat_AfterASendWhoseLineCouldNotBeWritten_SendsNothing()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();
        FileStream? held = null;
        draft.WhileSending = () =>
        {
            draft.WhileSending = null;
            held = AuditIsolation.HoldTheLog();
        };
        try
        {
            Assert.Equal(
                MutationOutcome.Applied,
                Assert.Throws<OperationOutcomeException>(() => service.Send(draft.EntryId, userDirection: UserWords)).Outcome);
        }
        finally
        {
            held?.Dispose();
        }

        SendOutcome repeat = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal(("already_sent", 1, 1), (repeat.Status, draft.SendCalls, draft.Reads));
        Assert.NotNull(repeat.SentAtUtc);
        Assert.Equal("supplier@example.com", Assert.Single(repeat.Recipients!).Address);
    }

    /// <summary>The log knows the mailbox and the account, and the answer names no recipients it does not have.</summary>
    [Fact]
    public void ARepeat_AfterTheServerStartedAgain_IsAnsweredFromTheLog()
    {
        Draft draft = new Draft();
        using (MailService before = draft.Service())
        {
            Assert.Equal("sent", before.Send(draft.EntryId, userDirection: UserWords).Status);
        }

        using MailService after = draft.Service();
        SendOutcome repeat = after.Send(draft.EntryId);

        Assert.Equal(("already_sent", "Work", "me@example.com"), (repeat.Status, repeat.Store, repeat.Account));
        Assert.Equal((null, null, null), (repeat.Subject, repeat.Recipients, repeat.RecipientsTruncated));
        Assert.Equal((1, 1), (draft.Reads, draft.SendCalls));
    }

    [Fact]
    public void ARepeat_AfterALostAnswer_WhenTheDraftReadsSent_SendsNothing()
    {
        Draft draft = new Draft { SendThrows = () => new TimeoutException("Outlook did not respond to 'TrySendDraft' within 300000 ms.") };
        using MailService service = draft.Service();

        OperationOutcomeException lost = Assert.Throws<OperationOutcomeException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));
        Assert.Equal(MutationOutcome.Unknown, lost.Outcome);
        Assert.Contains("Call send again with the SAME id", lost.Message, StringComparison.Ordinal);

        // Outlook did send it: the draft now reads as sent, or waiting in the Outbox.
        draft.ReadsSent = true;
        SendOutcome repeat = service.Send(draft.EntryId, userDirection: UserWords);

        Assert.Equal("already_sent", repeat.Status);
        Assert.Contains("handed this draft to Outlook", repeat.Warning, StringComparison.Ordinal);
        Assert.Null(repeat.SentAtUtc);
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public void ARepeat_AfterALostAnswer_WhenTheDraftIsGone_SaysTheMailVeryProbablyWentOut()
    {
        // On Exchange a sent draft's EntryID stops resolving at all. With a send of ours handed to Outlook
        // before, a draft that is gone is a mail that very probably went - not a draft to write again.
        Draft draft = new Draft { SendThrows = () => new InvalidOperationException("The COM host exited while serving 'TrySendDraft'.") };
        using MailService service = draft.Service();
        Assert.Equal(
            MutationOutcome.Unknown,
            Assert.Throws<OperationOutcomeException>(() => service.Send(draft.EntryId, userDirection: UserWords)).Outcome);

        draft.Gone = true;
        OperationOutcomeException repeat = Assert.Throws<OperationOutcomeException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal(MutationOutcome.Unchanged, repeat.Outcome);
        Assert.Contains("Nothing was sent by this call", repeat.Message, StringComparison.Ordinal);
        Assert.Contains("very probably went out", repeat.Message, StringComparison.Ordinal);
        Assert.Contains("Do not write or send the mail again", repeat.Message, StringComparison.Ordinal);
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public void ASendTheComLayerStoppedBeforeSend_DoesNotCountAsOneThatWentOut()
    {
        // The draft changed between the check and the send, so the COM layer stopped before Outlook was asked. That start is no mail on its
        // way, and a draft that is deleted after it is one that could not be opened, and no more.
        Draft draft = new Draft { SendRefusal = "ContentChangedSinceToken" };
        using MailService service = draft.Service();
        Assert.Equal(
            "draft_changed",
            Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, userDirection: UserWords)).Reason);

        draft.Gone = true;
        InvalidOperationException repeat = Assert.Throws<InvalidOperationException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Contains("could not be opened", repeat.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("very probably", repeat.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnItemThatReadsSent_WithNoSendOfOurs_IsStillRefused()
    {
        Draft draft = new Draft { ReadsSent = true };
        using MailService service = draft.Service();

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId));

        Assert.Equal("not_an_unsent_draft", refusal.Reason);
        Assert.Equal(0, draft.SendCalls);
    }

    [Fact]
    public void ACallCancelledBeforeOutlookHadIt_IsRecordedAsNotDispatched_AndTheCancellationGoesOn()
    {
        // A cancellation reaches this point only before the send is with Outlook: after that the answer is
        // waited for (T3 ComHostTurnTests). So a draft gone afterwards is not taken for a mail that went out.
        Draft draft = new Draft { SendThrows = () => new OperationCanceledException("The client cancelled the request.") };
        using MailService service = draft.Service();

        Assert.Throws<OperationCanceledException>(() => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.True(
            AuditLines.IndexOf(AuditLines.Of(draft.EntryId), " op=send_refused ", "reason=\"send_not_dispatched\"") >= 0,
            "a send cancelled before Outlook had it must leave a line that says so");
        Assert.True(AuditLines.IndexOf(AuditLines.Of(draft.EntryId), " op=send_outcome_unknown ", string.Empty) < 0);

        draft.Gone = true;
        InvalidOperationException repeat = Assert.Throws<InvalidOperationException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));
        Assert.DoesNotContain("very probably went out", repeat.Message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(NotReadyFailures.Names), MemberType = typeof(NotReadyFailures))]
    public async Task ASendOutlookWasNotReadyFor_SaysNothingChanged_AndADraftGoneLaterIsNoMailThatWentOut(string why)
    {
        Draft draft = new Draft { SendThrows = () => NotReadyFailures.Create(why) };
        using MailService service = draft.Service();

        JsonElement error = await ErrorOf(() => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Equal(NotReadyFailures.Create(why).Message, error.GetProperty("message").GetString());
        IReadOnlyList<string> lines = AuditLines.Of(draft.EntryId);
        Assert.True(AuditLines.IndexOf(lines, " op=send_refused ", "reason=\"send_not_dispatched\"") >= 0, "the send_started line was left open");
        Assert.True(AuditLines.IndexOf(lines, " op=send_outcome_unknown ", string.Empty) < 0);

        draft.Gone = true;
        InvalidOperationException repeat = Assert.Throws<InvalidOperationException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));
        Assert.DoesNotContain("very probably went out", repeat.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AHostThatDiedOverTheSend_LeavesItsOutcomeUnknown()
    {
        Draft draft = new Draft { SendThrows = () => new ComHostUnavailableException("The COM host exited.", MutationOutcome.Unknown) };
        using MailService service = draft.Service();

        OperationOutcomeException lost = Assert.Throws<OperationOutcomeException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal(MutationOutcome.Unknown, lost.Outcome);
        Assert.Contains("Call send again with the SAME id", lost.Message, StringComparison.Ordinal);
        Assert.True(AuditLines.IndexOf(AuditLines.Of(draft.EntryId), " op=send_outcome_unknown ", string.Empty) >= 0);
    }

    [Fact]
    public void ASendOutlookRefused_WithTheDraftStillUnsent_NamesTheLikelyCauses_AndTheSafeRepeat()
    {
        Draft draft = new Draft { SendRefusal = OutlookComSession.SendCallFailedDraftUnsentPrefix + "COMException 0x80004004" };
        using MailService service = draft.Service();

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(
            () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal(MutationOutcome.Unknown, failure.Outcome);
        Assert.Contains("0x80004004", failure.Message, StringComparison.Ordinal);
        Assert.Contains("still reads as unsent", failure.Message, StringComparison.Ordinal);
        Assert.Contains("a program is trying to send mail", failure.Message, StringComparison.Ordinal);
        Assert.Contains("cannot resolve", failure.Message, StringComparison.Ordinal);
        Assert.Contains("call send again with the SAME id", failure.Message, StringComparison.Ordinal);
        Assert.Contains("Do not write the mail again", failure.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- the wire

    /// <summary>An agent that is told of an error after the mail went out sends it again.</summary>
    [Fact]
    public async Task AMailThatWentOut_ReachesTheWire_AsNoError()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.NotEqual(true, result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        Assert.Equal("sent", parsed.RootElement.GetProperty("status").GetString());
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public async Task ARefusal_ReachesTheWire_AsUnchanged_AndAsksForNoFreshToken()
    {
        Draft draft = new Draft();
        using MailService service = draft.Service();

        CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => service.Send(draft.EntryId, "confirm-ffffffff-ffffffffffffffff"));

        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(
            Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal("SendRefused", error.GetProperty("type").GetString());
        Assert.Equal("wrong_confirm_token", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        string advice = error.GetProperty("advice").GetString()!;
        Assert.StartsWith("Nothing was sent.", advice, StringComparison.Ordinal);
        Assert.DoesNotContain("fresh token", advice, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, draft.SendCalls);
    }

    private static async Task<JsonElement> ErrorOf(Func<SendOutcome> call)
    {
        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, call);
        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        return parsed.RootElement.GetProperty("error").Clone();
    }

    // ---------------------------------------------------------------- a draft in Deleted Items

    [Fact]
    public void ThePreview_OfADraftDiscardDraftThrewAway_SaysWhereItLiesWhoPutItThereAndWhen_AndTheCodeSendsIt()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        AuditLog.Append("discard_draft", ("entryId", NewEntryId()), ("newEntryId", draft.EntryId));
        using MailService service = draft.Service();

        SendOutcome preview = service.Send(draft.EntryId);

        Assert.StartsWith(MailService.SendPreviewWarning, preview.Warning, StringComparison.Ordinal);
        Assert.Matches(
            "This draft lies in Deleted Items \\(folder 'Deleted Items'\\): discard_draft put it there at "
            + "[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2} UTC\\. "
            + "Find out why it was thrown away, and tell the user when you ask\\.$",
            preview.Warning);
        Assert.Equal("sent", service.Send(draft.EntryId, preview.ConfirmToken).Status);
        Assert.Equal(1, draft.SendCalls);
        Assert.DoesNotContain(AuditLines.Of(draft.EntryId), l => l.Contains(" op=send_held_back ", StringComparison.Ordinal));
    }

    [Fact]
    public async Task TheUsersWords_ForADraftInDeletedItems_AreHeldBackOnce_AndTheSameCallWithTheCodeSends()
    {
        // No discard_draft line names it, so it was somebody else; and it lies in a folder below Deleted Items.
        Draft draft = new Draft { ThrownAwayIn = "Old orders" };
        using MailService service = draft.Service();

        JsonElement error = await ErrorOf(() => service.Send(draft.EntryId, userDirection: UserWords));

        Assert.Equal("HeldBack", error.GetProperty("type").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        string held = error.GetProperty("message").GetString()!;
        string code = HeldBackAnswer.CodeIn(held);
        Assert.Equal(
            "Held back once, and the call is valid: the mail was not sent, because the draft lies in Deleted Items (folder "
            + "'Old orders'), and OutlookAI has no record of putting it there: most probably the user or another program did. "
            + "Find out why it was thrown away, and ask the user if their words do not clearly mean this mail. "
            + "If you meant it, send the same call again with this code in 'held_back_code', and it will go through: " + code,
            held);
        Assert.Equal(0, draft.SendCalls);
        string line = Assert.Single(AuditLines.Of(draft.EntryId));
        Assert.Contains(" op=send_held_back ", line, StringComparison.Ordinal);
        Assert.Contains("reason=\"in_deleted_items\"", line, StringComparison.Ordinal);
        Assert.Contains("userDirection=\"" + UserWords + "\"", line, StringComparison.Ordinal);

        // Without the code, or with a wrong one, nobody has read that.
        Assert.All(
            new[] { null, "abc", code[1..] },
            wrong => Assert.Equal(held, Assert.Throws<HeldBackException>(() => service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: wrong)).Message));
        Assert.Equal(0, draft.SendCalls);

        // A repeat that fails for another reason has not gone through, and is not held back a second time.
        draft.SendThrows = () => NotReadyFailures.Create(nameof(OutlookBusyException));
        Assert.Throws<OutlookBusyException>(() => service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code));
        draft.SendThrows = null;
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code).Status);
        Assert.Equal(2, draft.SendCalls);
    }

    [Fact]
    public void ADraftInDeletedItemsThatChanged_IsHeldBackAgain_AndNewWordsForTheSameMailGoThrough()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        using MailService service = draft.Service();
        string code = HeldBack(service, draft);

        draft.Body += " And one more line.";
        string ofTheChangedOne = HeldBack(service, draft, code);
        Assert.NotEqual(code, ofTheChangedOne);
        Assert.Equal(0, draft.SendCalls);

        // The user was asked, and answered: their new words are about this mail as it is now.
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: "Yes, send that one after all.", heldBackCode: ofTheChangedOne).Status);
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public void AnAuditLogThatCannotBeWritten_CostsNeitherTheHoldBackNorARefusalItsWords()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        using MailService service = draft.Service();
        AuditLog.Append("send_test");
        string code;
        using (AuditIsolation.HoldTheLog())
        {
            // An error about the log here would keep the code from the one who has to send it back.
            HeldBackException held = Assert.Throws<HeldBackException>(() => service.Send(draft.EntryId, userDirection: UserWords));
            Assert.Contains("lies in Deleted Items", held.Message, StringComparison.Ordinal);
            code = HeldBackAnswer.CodeIn(held.Message);
            SendRefusedException refused = Assert.Throws<SendRefusedException>(() => service.Send(draft.EntryId, "WRONG1"));
            Assert.Equal("wrong_confirm_token", refused.Reason);
        }

        Assert.Equal(0, draft.SendCalls);
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code).Status);
    }

    /// <summary>
    /// The preview tells of Deleted Items too, and its own code sends the draft. It gives none for the user's words: it must not point at them as a
    /// way around the question it has just put.
    /// </summary>
    [Fact]
    public void AfterThePreviewOfADraftInDeletedItems_TheUsersWordsAloneAreStillHeldBackOnce()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        using MailService service = draft.Service();
        SendOutcome preview = service.Send(draft.EntryId);
        Assert.DoesNotContain(HeldBackException.CodeArgument, preview.Warning, StringComparison.Ordinal);
        string code = HeldBack(service, draft);
        Assert.Equal(0, draft.SendCalls);
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code).Status);
        Assert.Equal(1, draft.SendCalls);
    }

    [Fact]
    public void WhenADraftInDeletedItemsChangedAfterItsPreview_ThatCodeIsSetAside_AndTheUsersWordsAreHeldBackOnce()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        using MailService service = draft.Service();
        string token = service.Send(draft.EntryId).ConfirmToken!;
        draft.Subject = "Order 4712";

        string code = HeldBackAnswer.CodeIn(
            Assert.Throws<HeldBackException>(() => service.Send(draft.EntryId, token, userDirection: UserWords)).Message);
        Assert.Equal("sent", service.Send(draft.EntryId, token, userDirection: UserWords, heldBackCode: code).Status);
        Assert.Equal(1, draft.SendCalls);
    }

    /// <summary>Outlook can still be at work on it, so another call with the same code is no second send.</summary>
    [Fact]
    public void ASendWhoseCallerLeft_KeepsTheCodeUntilItIsOver()
    {
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        using MailService service = draft.Service();
        string code = HeldBack(service, draft);
        using CancellationTokenSource left = new();
        service.RequestToken = () => left.Token;
        string? beside = null;
        draft.SendThrows = () =>
        {
            left.Cancel();
            beside ??= HeldBack(service, draft, code);
            return NotReadyFailures.Create(nameof(OutlookBusyException));
        };

        Assert.Throws<OutlookBusyException>(() => service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code));
        Assert.Equal((code, 1), (beside, draft.SendCalls));

        draft.SendThrows = null;
        Assert.Equal("sent", service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code).Status);
    }

    /// <summary>The code of a send that is held back. It comes with the user's words alone.</summary>
    private static string HeldBack(MailService service, Draft draft, string? code = null) =>
        HeldBackAnswer.CodeIn(Assert.Throws<HeldBackException>(() => service.Send(draft.EntryId, userDirection: UserWords, heldBackCode: code)).Message);

    // ---------------------------------------------------------------- the history the repeats read

    [Fact]
    public void ALogWhoseStartCannotBeRead_StopsNeitherThePreviewNorTheSend_AndSaysNothingOfWhoThrewTheDraftAway()
    {
        // Another program holds a lock on the log's first byte: a read fails there, while an append, which needs
        // only the last byte, goes through. So the call keeps its own record and only the look back is missing.
        Draft draft = new Draft { ThrownAwayIn = "Deleted Items" };
        AuditLog.Append("discard_draft", ("entryId", draft.EntryId));
        using MailService service = draft.Service();
        using FileStream held = new FileStream(AuditLog.EffectiveLogPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        held.Lock(0, 1);

        SendOutcome preview = service.Send(draft.EntryId);
        Assert.Equal("confirmation_required", preview.Status);
        Assert.Contains(
            "This draft lies in Deleted Items (folder 'Deleted Items'). Find out why", preview.Warning, StringComparison.Ordinal);
        Assert.Equal("sent", service.Send(draft.EntryId, preview.ConfirmToken).Status);

        held.Unlock(0, 1);
        Assert.True(AuditLines.IndexOf(AuditLines.Of(draft.EntryId), " op=send ", "approvedBy=\"confirm_token\"") >= 0);
    }

    [Fact]
    public void TheHistory_ASendLine_SettlesIt_HoweverManyAnswersCameAfter()
    {
        string id = NewEntryId();
        AuditLog.Append(SendHistory.Started, ("entryId", id));
        AuditLog.Append(SendHistory.Sent, ("entryId", id));
        for (int i = 0; i < 40; i++)
        {
            // More repeat answers than the first read takes in: the send line is found by the second.
            AuditLog.Append(SendHistory.Refused, ("entryId", id), ("reason", "already_sent"));
        }

        SendHistoryEntry? latest = new SendHistory().Latest(id.ToLowerInvariant());

        Assert.NotNull(latest);
        Assert.True(latest!.WasSent);
    }

    [Fact]
    public void TheHistory_AStartWithNoEnd_IsASendThatMayHaveGone_AndARefusalBeforeAnyStartLeavesItSo()
    {
        string id = NewEntryId();
        Assert.Null(new SendHistory().Latest(id));

        AuditLog.Append(SendHistory.Started, ("entryId", id));
        Assert.Equal(SendHistory.Started, new SendHistory().Latest(id)!.Operation);

        // A later call whose code did not fit never reached Outlook; it says nothing about the earlier start.
        AuditLog.Append(SendHistory.Refused, ("entryId", id), ("reason", "wrong_confirm_token"));
        Assert.Equal(SendHistory.Started, new SendHistory().Latest(id)!.Operation);
        Assert.False(new SendHistory().Latest(id)!.WasSent);
    }

    [Fact]
    public void TheHistory_ARefusalAfterTheStart_EndsThatStart()
    {
        string id = NewEntryId();
        AuditLog.Append(SendHistory.Started, ("entryId", id));
        AuditLog.Append(SendHistory.Refused, ("entryId", id), ("reason", "draft_changed"), (SendHistory.SendStartedField, "true"));

        Assert.Null(new SendHistory().Latest(id));

        // An earlier start whose answer never came back still counts.
        string earlier = NewEntryId();
        AuditLog.Append(SendHistory.Started, ("entryId", earlier));
        AuditLog.Append(SendHistory.OutcomeUnknown, ("entryId", earlier), ("reason", "TimeoutException"));
        AuditLog.Append(SendHistory.Started, ("entryId", earlier));
        AuditLog.Append(SendHistory.Refused, ("entryId", earlier), ("reason", "send_abandoned"), (SendHistory.SendStartedField, "true"));
        Assert.Equal(SendHistory.OutcomeUnknown, new SendHistory().Latest(earlier)!.Operation);
    }

    // ---------------------------------------------------------------- helpers

    /// <summary>A draft EntryID no other test uses, so the shared throwaway audit log holds only this test's lines for it.</summary>
    private static string NewEntryId()
    {
        return ("00000000" + Guid.NewGuid().ToString("N") + Guid.NewGuid().ToString("N") + "0000000000000000")
            .ToUpperInvariant()
            .Substring(0, 80);
    }

    /// <summary>
    /// The send_started line and the send line after it both say the user's words approved the mail, carry
    /// the words, and name why the code beside them was set aside.
    /// </summary>
    private static void AssertBothLinesSayTheWordsApproved(string entryId, string reason)
    {
        IReadOnlyList<string> lines = AuditLines.Of(entryId);
        string setAside = "confirmTokenIgnored=\"" + reason + "\"";
        int started = AuditLines.IndexOf(lines, " op=send_started ", setAside);
        int done = AuditLines.IndexOf(lines, " op=send ", setAside);
        Assert.True(started >= 0, "no send_started line names the code set aside (" + reason + ")");
        Assert.True(done > started, "the send line must name the code set aside too, and follow its send_started line");
        foreach (int i in new[] { started, done })
        {
            Assert.Contains("approvedBy=\"user_direction\"", lines[i], StringComparison.Ordinal);
            Assert.Contains("userDirection=\"" + UserWords + "\"", lines[i], StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// One saved draft in a stand-in session: what the state read answers, and what a send does - sends,
    /// throws, or answers with the COM layer's refusal. After a send it goes on reading as it did, unsent,
    /// unless a test says otherwise.
    /// </summary>
    private sealed class Draft
    {
        internal string EntryId { get; } = NewEntryId();

        internal string Subject { get; set; } = "Order 4711";

        internal string Body { get; set; } = "Dear supplier,\r\nplease confirm the order.";

        internal IReadOnlyList<ComRecipientInfo> Recipients { get; set; } =
            new[] { new ComRecipientInfo("to", "Supplier", "supplier@example.com") };

        internal IReadOnlyList<ComAttachmentInfo>? Attachments { get; set; }

        internal string? Account { get; set; } = "me@example.com";

        internal bool ReadsSent { get; set; }

        /// <summary>The folder under Deleted Items it lies in, or null while it lies in Drafts.</summary>
        internal string? ThrownAwayIn { get; set; }

        internal bool Gone { get; set; }

        /// <summary>
        /// What the person has typed in the draft's open window and not saved, or null; saved there, it is the draft's text.
        /// Outlook gives it before that already, to whoever opens the draft by its id (seen with LTSC 2024).
        /// </summary>
        internal string? TypedInItsWindow { get; set; }

        /// <summary>What the session says of the draft's window, or null; then nothing there is saved.</summary>
        internal string? OfItsWindow { get; set; }

        /// <summary>How it goes out, beside what it holds.</summary>
        internal ComDraftDelivery Delivery { get; set; } = ComDraftDelivery.Plain;

        internal int LinkedPictures { get; set; }

        /// <summary>The other accounts that deliver into its mailbox, when it names none of them.</summary>
        internal IReadOnlyList<string> OtherAccounts { get; set; } = Array.Empty<string>();

        /// <summary>The account in its From, when that is another mailbox's.</summary>
        internal string? AccountInFrom { get; set; }

        /// <summary>How often Outlook was asked for it.</summary>
        internal int Reads { get; private set; }

        /// <summary>The draft as Outlook's object model shows it; when set, both calls read it with the product's own read and check.</summary>
        internal FakeOutlookItem? Item { get; set; }

        internal Func<Exception>? SendThrows { get; set; }

        /// <summary>Runs while Outlook is asked for the draft.</summary>
        internal Action? WhileRead { get; set; }

        /// <summary>Runs while Outlook sends it.</summary>
        internal Action? WhileSending { get; set; }

        internal string? SendRefusal { get; set; }

        internal int SendCalls { get; private set; }

        internal List<string> SentWithHash { get; } = new List<string>();

        internal MailService Service() => new MailService(new DirectGateway(ForwardingSession.Create(Handle)));

        internal string Hash() => SendContentHash.Of(State(), null);

        private ComSendableDraftState State() => new ComSendableDraftState(
            EntryId, "store-work", "Work", ThrownAwayIn ?? "Drafts", Subject, ReadsSent, TypedInItsWindow ?? Body, Account, Recipients,
            Attachments, null, inDeletedItems: ThrownAwayIn != null, delivery: Delivery, otherAccounts: OtherAccounts, accountInFrom: AccountInFrom,
            linkedPictures: LinkedPictures);

        private object? Handle(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.TryReadItem):
                    ProxyArgs.SetOut(method, args, "error", null);
                    return new ComItemDetail(
                        EntryId, "Work", @"\\Work\Drafts", 43, Subject, null, null, null, null, Recipients, (bool)args![3]! ? Body : string.Empty, Body.Length,
                        "plain", Attachments ?? [], null, null, null, null, null);

                case nameof(IOutlookSession.TryGetSendableDraftState):
                    Reads++;
                    WhileRead?.Invoke();
                    if (Gone)
                    {
                        ProxyArgs.SetOut(method, args, "error", ComErrorTokens.ItemNotFound);
                        return null;
                    }

                    ProxyArgs.SetOut(method, args, "error", null);
                    if (Item != null)
                    {
                        return ReadItem();
                    }

                    return State();

                case nameof(IOutlookSession.GetStoreDetails):
                    return Array.Empty<ComStoreDetail>();

                case nameof(IOutlookSession.TrySaveOpenDraft):
                    ProxyArgs.SetOut(method, args, "error", OfItsWindow);
                    if (TypedInItsWindow == null || OfItsWindow != null)
                    {
                        return false;
                    }

                    (Body, TypedInItsWindow) = (TypedInItsWindow, null);
                    return true;

                case nameof(IOutlookSession.TrySendDraft):
                    SendCalls++;
                    WhileSending?.Invoke();
                    if (SendThrows != null)
                    {
                        throw SendThrows();
                    }

                    ComSendableDraftState? now = Item == null ? null : ReadItem();
                    string? refusal = now == null ? SendRefusal : OutlookComSession.WhatStopsTheSend(now, (string)args![2]!, (string?)args[3]);
                    if (refusal != null)
                    {
                        ProxyArgs.SetOut(method, args, "error", refusal);
                        return null;
                    }

                    SentWithHash.Add((string)args![2]!);
                    ProxyArgs.SetOut(method, args, "error", null);
                    return new ComSendResult(EntryId, "Work", Account!, null, Subject, now?.Recipients ?? Recipients);

                default:
                    throw new NotSupportedException("The stand-in draft was asked for " + method.Name + ", which send is not expected to need.");
            }
        }

        private ComSendableDraftState ReadItem() =>
            OutlookComSession.ReadSendable(Item!, OutlookComSession.SnapshotDraft(Item!), ReadsSent, Account);
    }
}
