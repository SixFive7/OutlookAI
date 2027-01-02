// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the session itself does with a draft that is sent, on an Outlook in memory (<see cref="StandInOutlook"/>): what it
/// reads, from which account the mail goes, and when nothing goes at all. What Outlook makes of a <c>Send()</c> is for the live
/// tests to see.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SendingSessionTests : IDisposable
{
    /// <summary>Where Outlook keeps the account's name with a draft (PidLidInternetAccountName).</summary>
    private const string AccountName = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/8580001F";

    private readonly StandInOutlook _outlook = new();
    private readonly StandInMailbox _mailbox;
    private readonly OutlookComSession _session;
    private readonly StandInMailItem _draft;

    public SendingSessionTests()
    {
        _mailbox = _outlook.AddMailbox("me@example.com");
        _outlook.AddAccount("me@example.com", _mailbox);
        _draft = _mailbox.Drafts.Put();
        _session = _outlook.Session();
    }

    public void Dispose() => _session.Dispose();

    // ------------------------------------------------------------------ the send

    [Theory]
    [InlineData(null, "")]
    [InlineData("boss@example.com", "boss@example.com")]
    [InlineData("  ", "")]
    public void AnApprovedDraft_GoesOutOnce_FromTheAccountOfItsMailbox(string? onBehalfOf, string asWritten)
    {
        // Another account stands first, and Outlook would send from that one.
        _outlook.Profile.AllAccounts.Insert(0, new StandInAccount("other@example.com", "other", _outlook.AddMailbox("other@example.com")));

        ComSendResult? sent = Send(Code(onBehalfOf), onBehalfOf, out string? error);

        Assert.Null(error);
        Assert.Equal(["Send"], _draft.Done);
        Assert.Equal(("me@example.com", asWritten), _draft.SentAs);
        Assert.Equal(("me@example.com", "ann@example.com"), (sent!.AccountSmtp, Assert.Single(sent.Recipients).Address));
    }

    [Fact]
    public void ADraftThatIsNotTheApprovedOne_IsNotSent()
    {
        string code = Code();
        _draft.Body = "Please cancel the order.";

        Assert.Null(Send(code, null, out string? error));

        Assert.Equal("ContentChangedSinceToken", error);
        Assert.Empty(_draft.Done);
    }

    /// <summary>Outlook does not always take the account over, gives no error for it, and then sends from the default account.</summary>
    [Fact]
    public void AnAccountThatOutlookDidNotTakeOver_StopsTheSend_AndLeavesNoNameOnTheDraft()
    {
        string code = Code("boss@example.com");
        _draft.KeepsItsAccount = true;

        Assert.Null(Send(code, "boss@example.com", out string? error));

        Assert.Equal("SendIdentityVerificationFailed", error);
        Assert.Empty(_draft.Done);
        Assert.Equal(string.Empty, _draft.SentOnBehalfOfName);
    }

    /// <summary>The person who has the draft open would otherwise send it from what this attempt wrote there.</summary>
    [Fact]
    public void ASendThatOutlookRefused_GivesTheDraftItsOwnFromBack()
    {
        StandInAccount another = _outlook.AddAccount("work@example.com", _outlook.AddMailbox("work@example.com"));
        _draft.SendUsingAccount = another;
        _draft.SentOnBehalfOfName = "The board";
        string code = Code("boss@example.com");
        _draft.OnSend = () => throw FakeOutlookItem.Refusal();

        Assert.Null(Send(code, "boss@example.com", out string? error));

        Assert.Equal(OutlookComSession.SendCallFailedDraftUnsentPrefix + "COMException 0x80004005", error);
        Assert.Equal(("me@example.com", "boss@example.com"), _draft.SentAs);
        Assert.Equal((another, "The board"), (_draft.SendUsingAccount, _draft.SentOnBehalfOfName));
    }

    [Fact]
    public void ADraftInAMailboxNoAccountDeliversInto_IsNotSent()
    {
        StandInMailItem shared = _outlook.AddMailbox("shared@example.com").Drafts.Put();

        Assert.Null(_session.TryGetSendableDraftState(shared.EntryID, null, out _)!.ResolvedAccountSmtp);
        Assert.Null(_session.TrySendDraft(shared.EntryID, null, "a code", "shared@example.com", out string? error));

        Assert.Equal("NoSendingAccountForStore", error);
        Assert.Empty(shared.Done);
    }

    /// <summary>
    /// What a draft had in From is kept to put back when Outlook refuses the send. A name that did not read is not known, and
    /// writing nothing in its place would clear it in the window the person may send from next.
    /// </summary>
    [Fact]
    public void ANameInFromThatCannotBePutBack_IsNotWrittenOver()
    {
        StandInMailItem there = _outlook.OpenInAWindow(_draft);
        there.SentOnBehalfOfName = "The board";
        string code = Code("boss@example.com");
        there.NameInFromDoesNotRead = true;
        there.OnSend = () => throw FakeOutlookItem.Refusal();

        Assert.Null(Send(code, "boss@example.com", out string? error));

        there.NameInFromDoesNotRead = false;
        Assert.Equal((OutlookComSession.DraftNotReadWholePrefix + "the name in From", "The board"), (error, there.SentOnBehalfOfName));
        Assert.Empty(_draft.Done);
    }

    /// <summary>The account that sends is set in any case, so here it is only said that From is another than it was, or can be.</summary>
    [Fact]
    public void AnAccountInFromThatCannotBePutBack_IsSaidWhenOutlookRefusesTheSend()
    {
        StandInMailItem there = _outlook.OpenInAWindow(_draft);
        there.AccountDoesNotRead = 1;
        there.OnSend = () => throw FakeOutlookItem.Refusal();

        Assert.Null(Send(Code(), null, out string? error));

        Assert.StartsWith(OutlookComSession.SendCallFailedDraftUnsentPrefix + "COMException 0x80004005", error, StringComparison.Ordinal);
        Assert.Contains("ask the user to check it", error, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ several accounts

    /// <summary>A name is free text, so one account can be called by the address of another. Who was picked in From is told by the address.</summary>
    [Theory]
    [InlineData("account", false)]
    [InlineData("account", true)]
    [InlineData("name", false)]
    [InlineData("name", true)]
    public void AnAccountCalledByTheAddressOfAnother_IsNotThatOne(string namedBy, bool otherOrder)
    {
        StandInAccount misnamed = new("first@example.com", "second@example.com", _mailbox);
        StandInAccount second = new("second@example.com", "Second", _mailbox);
        List<StandInAccount> all = _outlook.Profile.AllAccounts;
        all.Clear();
        all.AddRange(otherOrder ? [second, misnamed] : [misnamed, second]);
        if (namedBy == "account")
        {
            _draft.SendUsingAccount = second;
        }
        else
        {
            // What Outlook keeps with a draft is the name of the account, and here it is that of the other one.
            _draft.PropertyAccessor.All[AccountName] = "second@example.com";
        }

        Assert.Equal((namedBy == "account" ? second : misnamed).SmtpAddress, State().ResolvedAccountSmtp);
        Assert.Empty(State().OtherAccounts);
    }

    /// <summary>A name that two accounts have says no more than no name at all.</summary>
    [Fact]
    public void ANameThatTwoAccountsHave_LeavesItOpenWhichOneSends()
    {
        _outlook.Profile.AllAccounts.Clear();
        _ = _outlook.AddAccount("first@example.com", _mailbox, "Work");
        _ = _outlook.AddAccount("second@example.com", _mailbox, "Work");
        _draft.PropertyAccessor.All[AccountName] = "Work";

        Assert.Equal(("first@example.com", "second@example.com", null), (State().ResolvedAccountSmtp, Assert.Single(State().OtherAccounts), State().AccountInFrom));
    }

    /// <summary>
    /// Outlook gives a reply the account the mail came in on. When it does not open that account in its list for a moment, the other
    /// one that delivers into the same data file is not put in its place.
    /// </summary>
    [Fact]
    public void TheAccountAMailHasItself_IsNotReplacedByItsNeighbour_WhenOutlookDoesNotOpenItInTheList()
    {
        _draft.SendUsingAccount = _outlook.Profile.AllAccounts[0];
        _outlook.AddAccount("second@example.com", _mailbox);
        _outlook.Profile.RefusedAccount = 1;

        Assert.Equal(("me@example.com", 0, null), (State().ResolvedAccountSmtp, State().OtherAccounts.Count, State().AccountInFrom));
        Assert.Equal("me@example.com", Send(Code(), null, out _)!.AccountSmtp);
    }

    /// <summary>
    /// Two accounts can deliver into one data file. The draft says which one it is for: in the account Outlook sends it from, or,
    /// once it was closed and opened again, in the name that Outlook keeps with it.
    /// </summary>
    [Theory]
    [InlineData("account")]
    [InlineData("address")]
    [InlineData("name")]
    public void OfTwoAccountsOnOneMailbox_TheOneTheDraftNamesSends(string namedBy)
    {
        StandInAccount second = _outlook.AddAccount("second@example.com", _mailbox, "My second account");
        if (namedBy == "account")
        {
            _draft.SendUsingAccount = second;
        }
        else
        {
            _draft.PropertyAccessor.All[AccountName] = namedBy == "name" ? second.DisplayName! : second.SmtpAddress!;
        }

        Assert.Equal(("second@example.com", 0), (State().ResolvedAccountSmtp, State().OtherAccounts.Count));
        Assert.Equal("second@example.com", Send(Code(), null, out _)!.AccountSmtp);
        Assert.Equal("second@example.com", _draft.SentAs.Account);
    }

    [Fact]
    public void OfTwoAccountsOnOneMailbox_ADraftThatNamesNone_SaysWhichOneSendsAndWhichDoesNot()
    {
        string code = Code();
        _outlook.AddAccount("second@example.com", _mailbox);

        ComSendableDraftState draft = State();

        Assert.Equal(("me@example.com", "second@example.com"), (draft.ResolvedAccountSmtp, Assert.Single(draft.OtherAccounts)));
        Assert.NotEqual(code, Code());
    }

    /// <summary>A person picks another account under From, and the draft stays in the mailbox it is in.</summary>
    [Fact]
    public void ADraftWhoseFromIsTheAccountOfAnotherMailbox_SaysSo()
    {
        string code = Code();
        _draft.SendUsingAccount = _outlook.AddAccount("work@example.com", _outlook.AddMailbox("work@example.com"));

        ComSendableDraftState draft = State();

        Assert.Equal(("me@example.com", "work@example.com"), (draft.ResolvedAccountSmtp, draft.AccountInFrom));
        Assert.NotEqual(code, Code());
    }

    /// <summary>The account that the draft names can be the one that Outlook does not open. That stops no preview, and is said as well.</summary>
    [Fact]
    public void AnAccountThatDoesNotOpen_StopsNoSend_AndIsNamedWhenTheDraftNamesIt()
    {
        StandInAccount refused = _outlook.AddAccount("work@example.com", _outlook.AddMailbox("work@example.com"));
        _outlook.Profile.RefusedAccount = 2;

        Assert.Equal(("me@example.com", null), (State().ResolvedAccountSmtp, State().AccountInFrom));

        _draft.PropertyAccessor.All[AccountName] = refused.SmtpAddress!;
        Assert.Equal(("me@example.com", "work@example.com"), (State().ResolvedAccountSmtp, State().AccountInFrom));
        Assert.Equal("me@example.com", Send(Code(), null, out _)!.AccountSmtp);
    }

    /// <summary>That no account delivers there is not known then, and would send the user to make the mail anew in another account.</summary>
    [Fact]
    public void ADraftOfAnAccountThatDoesNotOpen_IsNotCalledADraftWithoutOne()
    {
        StandInMailbox work = _outlook.AddMailbox("work@example.com");
        _ = _outlook.AddAccount("work@example.com", work);
        StandInMailItem draft = work.Drafts.Put();
        _outlook.Profile.RefusedAccount = 2;

        ComSendableDraftState state = _session.TryGetSendableDraftState(draft.EntryID, work.StoreID, out _)!;
        Assert.Null(_session.TrySendDraft(draft.EntryID, work.StoreID, "a code", null, out string? error));

        Assert.Equal((null, "COMException 0x80004005"), (state.ResolvedAccountSmtp, state.AccountNotOpened));
        Assert.Equal(ComErrorTokens.With(OutlookComSession.NoSendingAccountForStore, "COMException 0x80004005"), error);
        Assert.Empty(draft.Done);
        Assert.Null(State().AccountNotOpened);
    }

    // ------------------------------------------------------------------ the files

    /// <summary>A name and a size say too little: a price in it can change without either.</summary>
    [Fact]
    public void AFileReplacedByAnotherOfItsNameAndSize_IsNotTheApprovedOne()
    {
        _draft.Attachments = FakeOutlookList.Of(new FakeOutlookAttachment("offer.txt", "EUR 120"u8.ToArray()));
        string code = Code();
        _draft.Attachments = FakeOutlookList.Of(new FakeOutlookAttachment("offer.txt", "EUR 210"u8.ToArray()));

        Assert.Null(Send(code, null, out string? error));
        Assert.Equal("ContentChangedSinceToken", error);
        Assert.Empty(_draft.Done);

        _draft.Attachments = FakeOutlookList.Of(new FakeOutlookAttachment("offer.txt", "EUR 120"u8.ToArray()));
        Assert.NotNull(Send(code, null, out _));
    }

    /// <summary>An attached mail has no such content, and Outlook can refuse that of a file: the name and the size then have to do.</summary>
    [Fact]
    public void AnAttachmentWhoseContentDoesNotRead_StopsNoSend()
    {
        FakeOutlookAttachment mail = new("The plan.msg", [1, 2, 3]);
        mail.PropertyAccessor.All.Clear();
        _draft.Attachments = FakeOutlookList.Of(mail);

        Assert.NotNull(Send(Code(), null, out _));
    }

    // ------------------------------------------------------------------ what goes out beside the text

    [Theory]
    [InlineData("reply to")]
    [InlineData("on behalf of")]
    [InlineData("later")]
    [InlineData("read receipt")]
    [InlineData("delivery receipt")]
    [InlineData("importance")]
    public void HowADraftGoesOut_IsPartOfWhatIsApproved(string changed)
    {
        string code = Code();
        switch (changed)
        {
            case "reply to":
                _draft.ReplyRecipients = FakeOutlookList.Of(new FakeOutlookRecipient("Bob", "bob@example.com"));
                break;
            case "on behalf of":
                _draft.SentOnBehalfOfName = "The board";
                break;
            case "later":
                _draft.DeferredDeliveryTime = new DateTime(2030, 5, 1, 9, 0, 0, DateTimeKind.Unspecified);
                break;
            case "read receipt":
                _draft.ReadReceiptRequested = true;
                break;
            case "delivery receipt":
                _draft.OriginatorDeliveryReportRequested = true;
                break;
            case "importance":
                _draft.Importance = 2;
                break;
            default:
                throw new ArgumentException(changed, nameof(changed));
        }

        Assert.Null(Send(code, null, out string? error));
        Assert.Equal("ContentChangedSinceToken", error);
        Assert.NotNull(Send(Code(), null, out _));
    }

    /// <summary>The preview says it, because who gets the mail would see no picture there.</summary>
    [Fact]
    public void APictureThatOutlookDidNotStore_IsCountedForThePreview()
    {
        Assert.Equal(0, State().LinkedPictures);

        _draft.HTMLBody = "<p>See <img src=\"file:///C:/Pictures/plan.png\"></p>";

        Assert.Equal(1, State().LinkedPictures);
    }

    // ------------------------------------------------------------------ a mail that left

    /// <summary>A program that touches a mail in the Outbox can keep it from being sent, so nothing of it is read.</summary>
    [Fact]
    public void AMailThatWaitsInTheOutbox_IsNotRead()
    {
        _draft.Submitted = true;

        ComSendableDraftState waiting = State();

        Assert.True(waiting.IsSent);
        Assert.Equal((null, null, 0), (waiting.Subject, waiting.BodyText, waiting.Recipients.Count));
        Assert.False(waiting.RecipientsComplete);

        // One that went is only looked at.
        (_draft.Sent, _draft.Submitted) = (true, false);
        Assert.Equal((true, "Order 4711"), (State().IsSent, State().Subject));
        Assert.Null(Send("a code", null, out string? error));
        Assert.Equal("AlreadySent", error);
        Assert.Empty(_draft.Done);
    }

    /// <summary>
    /// "Already sent" is said only of a mail that says so itself. One that does not answer is not sent, and nobody is told that it
    /// went: the next call finds out.
    /// </summary>
    [Fact]
    public void AMailThatDoesNotSayWhetherItWasSent_IsNeitherSentNorCalledSent()
    {
        using MailService service = Service();
        const string Words = "Send it yourself, don't ask me.";
        _draft.OnSend = () => throw FakeOutlookItem.Refusal();
        Assert.Equal(MutationOutcome.Unknown, Assert.Throws<OperationOutcomeException>(() => service.Send(_draft.EntryID, userDirection: Words)).Outcome);
        _draft.OnSend = null;

        _draft.SentDoesNotRead = 1;
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(_draft.EntryID, userDirection: Words));

        Assert.Equal("draft_not_read_whole", refusal.Reason);
        Assert.Contains("nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("call send again", refusal.Message, StringComparison.Ordinal);

        _draft.SentDoesNotRead = 0;
        string code = Code();
        _draft.SentDoesNotRead = 1;
        Assert.Null(Send(code, null, out string? error));
        Assert.StartsWith(OutlookComSession.DraftNotReadWholePrefix, error, StringComparison.Ordinal);

        _draft.SentDoesNotRead = 0;
        Assert.Equal("sent", service.Send(_draft.EntryID, userDirection: Words).Status);
        Assert.Equal(["Send", "Send"], _draft.Done);
    }

    // ------------------------------------------------------------------ what happens after the service looked

    /// <summary>
    /// The service looks at the draft, and then asks the session to send it. What a preview would have said of it in between was
    /// said to nobody, so nothing goes, and the next call says it.
    /// </summary>
    [Theory]
    [InlineData("thrown away", "draft_changed", "lies in Deleted Items")]
    [InlineData("a window gives no answer", "windows_not_read", "did not say which mail it shows")]
    public void WhatHappensRightBeforeTheSend_StopsIt_AndIsInTheNextPreview(string what, string reason, string said)
    {
        StandInWindow window = new(StandInOutlook.OnTheScreen);
        _outlook.Inspectors.All.Add(window);
        Action? rightBefore = null;
        using MailService service = Service(() => rightBefore?.Invoke());
        string code = service.Send(_draft.EntryID).ConfirmToken!;
        rightBefore = () =>
        {
            if (what == "thrown away")
            {
                _draft.PutInto(_mailbox.DeletedItems);
            }
            else
            {
                window.GivesNoAnswer = true;
            }
        };

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(_draft.EntryID, code));

        Assert.Equal(reason, refusal.Reason);
        Assert.Contains("othing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(_draft.Done);

        SendOutcome again = service.Send(_draft.EntryID);
        Assert.Contains(said, again.Warning, StringComparison.Ordinal);
        Assert.Equal("sent", service.Send(_draft.EntryID, again.ConfirmToken).Status);
    }

    // ------------------------------------------------------------------ the window it is open in

    [Fact]
    public void WhatStandsInItsWindow_IsSavedAndApproved_AndTheMailOfTheWindowGoes()
    {
        StandInMailItem there = _outlook.OpenInAWindow(_draft);
        there.OnSend = () => _draft.Done.Add("from the window");

        // Nothing unsaved stands there, so nothing is saved: a save gives the pictures in the text new names.
        Assert.False(_session.TrySaveOpenDraft(_draft.EntryID, null, out string? error));
        Assert.Null(error);

        there.Saved = false;
        Assert.True(_session.TrySaveOpenDraft(_draft.EntryID, null, out error));
        Assert.Null(error);
        string code = Code();

        there.Saved = false;
        Assert.NotNull(Send(code, null, out error));
        Assert.Equal(["Save", "Save", "Send", "from the window"], _draft.Done);
    }

    [Fact]
    public void AReplyInTheReadingPane_IsNotSent()
    {
        string code = Code();
        _outlook.Explorers.All.Add(new StandInWindow(StandInOutlook.OnTheScreen) { ActiveInlineResponse = _draft.Again() });

        Assert.False(_session.TrySaveOpenDraft(_draft.EntryID, null, out string? ofItsWindow));
        Assert.Null(Send(code, null, out string? error));

        Assert.Equal((ComErrorTokens.OpenInReadingPane, ComErrorTokens.OpenInReadingPane), (ofItsWindow, error));
        Assert.Empty(_draft.Done);
    }

    /// <summary>It is told before the send, and then the send goes on: the user can want it all the same.</summary>
    [Fact]
    public void AWindowThatGivesNoAnswer_IsTold_AndStopsNoApprovedSend()
    {
        _outlook.Inspectors.All.Add(new StandInWindow(StandInOutlook.OnTheScreen) { GivesNoAnswer = true });

        Assert.False(_session.TrySaveOpenDraft(_draft.EntryID, null, out string? error));
        Assert.Equal(ComErrorTokens.With(ComErrorTokens.WindowsNotRead, "COMException 0x80004005"), error);

        using MailService service = Service();
        SendOutcome preview = service.Send(_draft.EntryID);
        Assert.Contains("did not say which mail it shows", preview.Warning, StringComparison.Ordinal);
        Assert.Equal("sent", service.Send(_draft.EntryID, preview.ConfirmToken).Status);
    }

    /// <summary>The service over this session. <paramref name="rightBeforeTheSend"/> runs when it asks the session to send.</summary>
    private MailService Service(Action? rightBeforeTheSend = null) => new(new DirectGateway(ForwardingSession.Create((method, args) =>
    {
        if (method.Name == nameof(IOutlookSession.TrySendDraft))
        {
            rightBeforeTheSend?.Invoke();
        }

        return method.Invoke(_session, BindingFlags.DoNotWrapExceptions, null, args, null);
    })));

    private ComSendableDraftState State()
    {
        ComSendableDraftState? state = _session.TryGetSendableDraftState(_draft.EntryID, _mailbox.StoreID, out string? error);
        Assert.Null(error);
        return state!;
    }

    private string Code(string? onBehalfOf = null) => SendContentHash.Of(State(), string.IsNullOrWhiteSpace(onBehalfOf) ? null : onBehalfOf);

    private ComSendResult? Send(string code, string? onBehalfOf, out string? error) =>
        _session.TrySendDraft(_draft.EntryID, _mailbox.StoreID, code, onBehalfOf, out error);
}
