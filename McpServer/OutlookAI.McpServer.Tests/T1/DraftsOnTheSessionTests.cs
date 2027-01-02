// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the session itself does with a mail that is answered, thrown away, moved or shown, on an Outlook in memory
/// (<see cref="StandInOutlook"/>). <see cref="SendingSessionTests"/> has the sending.
/// </summary>
public sealed class DraftsOnTheSessionTests : IDisposable
{
    private const string SearchKey = "http://schemas.microsoft.com/mapi/proptag/0x300B0102";

    private readonly StandInOutlook _outlook = new();
    private readonly StandInMailbox _mailbox;
    private readonly OutlookComSession _session;

    public DraftsOnTheSessionTests()
    {
        _mailbox = _outlook.AddMailbox("me@example.com");
        _session = _outlook.Session();
    }

    public void Dispose() => _session.Dispose();

    // ------------------------------------------------------------------ an answer

    [Theory]
    [InlineData(ComDerivedDraftKind.Reply, "Reply")]
    [InlineData(ComDerivedDraftKind.ReplyAll, "ReplyAll")]
    [InlineData(ComDerivedDraftKind.Forward, "Forward")]
    public void AnAnswer_IsMadeByTheCallOfItsKind(ComDerivedDraftKind kind, string asked)
    {
        StandInMailItem mail = _mailbox.Inbox.Put("The plan", new FakeOutlookRecipient("Me", "me@example.com"), new FakeOutlookRecipient("Bob", "bob@example.com", type: 2));

        _ = _session.TryCreateDerivedDraft(
            mail.EntryID, _mailbox.StoreID, kind, [], ComDraftBody.FromText("Fine."), display: false, signatureOverride: null, options: null, out _, out _);

        Assert.Equal([asked], mail.Done);
    }

    // ------------------------------------------------------------------ an Outlook that goes away

    /// <summary>A mail that could not be looked for is not a mail that is gone: that would send the caller to the other mailboxes, or to a new search.</summary>
    [Theory]
    [InlineData("reply")]
    [InlineData("update")]
    [InlineData("discard")]
    [InlineData("open")]
    [Trait("TimeZone", "Machine")]
    public void AnOutlookThatWentAway_IsNotAMailThatIsNotThere_AndNothingWasDone(string call)
    {
        StandInMailItem mail = _mailbox.Drafts.Put();
        _outlook.Profile.Gone = true;
        string? error = null;
        _ = call switch
        {
            "reply" => _session.TryCreateDerivedDraft(
                mail.EntryID, null, ComDerivedDraftKind.Reply, [], ComDraftBody.FromText("Fine."), false, null, null, out _, out error),
            "update" => _session.TryUpdateDraft(
                mail.EntryID, null, null, "Another", null, null, null, null, null, null, [], [], null, display: false, out error),
            "discard" => _session.TryDiscardDraft(mail.EntryID, null, out error),
            "open" => (object?)_session.TryDisplayItem(mail.EntryID, null, out error),
            _ => throw new ArgumentException(call, nameof(call)),
        };

        string token = call switch { "reply" => ComErrorTokens.DraftNotStarted, "update" => ComErrorTokens.RevisionNotSaved, _ => ComErrorTokens.NotStarted };
        Assert.Equal(ComErrorTokens.With(token, "COMException 0x800706BA"), error);
        Assert.Empty(mail.Done);
    }

    // ------------------------------------------------------------------ what a draft holds after a change

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnUpdate_CountsThePicturesThatAreOnlyALinkToAFile()
    {
        StandInMailItem draft = _mailbox.Drafts.Put();
        draft.HTMLBody = "<p>See <img src=\"file:///C:/Pictures/plan.png\"></p>";

        ComDraftUpdateResult? updated = _session.TryUpdateDraft(
            draft.EntryID, null, null, null, null, null, null, importance: 2, null, null, [], [], null, display: false, out string? error);

        Assert.Null(error);
        Assert.Equal((2, 1), (draft.Importance, updated!.LinkedPictures));
    }

    /// <summary>Outlook can refuse the two without an error that anybody would see: the mail then goes out as an ordinary one.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void AnUpdateWhoseImportanceAndReceiptOutlookRefuses_IsNotWhatWasAsked()
    {
        StandInMailItem draft = _mailbox.Drafts.Put();
        draft.RefusesOptions = true;

        ComDraftUpdateResult? updated = _session.TryUpdateDraft(
            draft.EntryID, null, null, null, null, null, null, importance: 2, requestReadReceipt: true, null, [], [], null, display: false, out string? error);

        Assert.Null(updated);
        Assert.StartsWith(ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, "importance, read receipt"), error, StringComparison.Ordinal);
    }

    /// <summary>
    /// Whether the first try attached the file is seen by the names of those the draft has. When these do not read, or one of them
    /// does not, the file would be attached a second time.
    /// </summary>
    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    [Trait("TimeZone", "Machine")]
    public void ARepeatThatCannotSeeWhatTheFirstTryAttached_AttachesNothing(int refused)
    {
        StandInMailItem draft = _mailbox.Drafts.Put();
        draft.Attachments = FakeOutlookList.Of(
            new FakeOutlookAttachment("terms.pdf", new byte[1]), new FakeOutlookAttachment("offer.pdf", new byte[1])).Refusing(refused);

        ComDraftUpdateResult? updated = _session.TryUpdateDraft(
            draft.EntryID, null, null, null, null, null, null, null, null, null, [@"C:\x\offer.pdf"], [], new ComDraftUpdateResume(["terms.pdf"]),
            display: false, out string? error);

        Assert.Null(updated);
        Assert.Equal("the attachments of the draft did not read, so no file was attached", error);
    }

    // ------------------------------------------------------------------ throwing a draft away

    /// <summary>
    /// The id it has in Deleted Items is the way back. Another mail of the same subject there is not it, and a wrong id would bring
    /// that one back.
    /// </summary>
    [Fact]
    public void ADiscardedDraft_IsFoundAgainByWhatNoOtherMailHas()
    {
        StandInMailItem draft = _mailbox.Drafts.Put("RE: The plan");
        draft.PropertyAccessor.All[SearchKey] = new byte[] { 1, 2, 3, 4 };
        foreach (byte last in new byte[] { 5, 6 })
        {
            _mailbox.DeletedItems.Put("RE: The plan").PropertyAccessor.All[SearchKey] = new byte[] { 1, 2, 3, last };
        }

        string before = draft.EntryID;
        ComDraftDiscardResult? discarded = _session.TryDiscardDraft(before, _mailbox.StoreID, out string? error);

        Assert.Null(error);
        Assert.NotEqual(before, draft.EntryID);
        Assert.Equal(draft.EntryID, discarded!.NewEntryId);
    }

    /// <summary>
    /// A copy of a mail has all that the mail is known by. When one lies in Deleted Items already, nobody can say which of the two is
    /// the draft that was thrown away.
    /// </summary>
    [Fact]
    public void ADiscardedDraftOfWhichACopyLayThereAlready_HasNoIdToGoBackTo()
    {
        StandInMailItem draft = _mailbox.Drafts.Put("RE: The plan");
        StandInMailItem copy = _mailbox.DeletedItems.Put("RE: The plan");
        draft.PropertyAccessor.All[SearchKey] = copy.PropertyAccessor.All[SearchKey] = new byte[] { 1, 2, 3, 4 };

        ComDraftDiscardResult? discarded = _session.TryDiscardDraft(draft.EntryID, _mailbox.StoreID, out string? error);

        Assert.Null(error);
        Assert.NotNull(discarded);
        Assert.Null(discarded.NewEntryId);
    }

    /// <summary>Some data files open a mail only when the store is named with its id.</summary>
    [Fact]
    public void ADiscardedDraftInAStoreThatHasToBeNamed_IsFoundAgain()
    {
        StandInMailbox second = _outlook.AddMailbox("other@example.com");
        StandInMailItem draft = second.Drafts.Put("RE: The plan");
        draft.PropertyAccessor.All[SearchKey] = new byte[] { 1, 2, 3, 4 };
        _outlook.Profile.HasToBeNamed = second;

        ComDraftDiscardResult? discarded = _session.TryDiscardDraft(draft.EntryID, second.StoreID, out string? error);

        Assert.Null(error);
        Assert.Equal(draft.EntryID, discarded!.NewEntryId);
    }

    [Fact]
    public void ADiscardedDraftThatCannotBeToldFromAnother_HasNoIdToGoBackTo()
    {
        FakeOutlookList items = FakeOutlookList.Of(Mail("RE: The plan", key: null), Mail("RE: The plan", key: 7));

        Assert.Null(OutlookComSession.FindSameMail(items, "RE: The plan", null, "AA"));
        Assert.Null(OutlookComSession.FindSameMail(items, "RE: The plan", "08", "AA"));
        Assert.NotNull(OutlookComSession.FindSameMail(items, "RE: The plan", "07", "AA"));

        StandInMailItem Mail(string subject, byte? key)
        {
            StandInMailItem mail = _mailbox.DeletedItems.Put(subject);
            if (key is byte value)
            {
                mail.PropertyAccessor.All[SearchKey] = new[] { value };
            }

            return mail;
        }
    }

    /// <summary>The user is at work in it, or may be, and what they typed would be lost.</summary>
    [Theory]
    [InlineData("in a window with changes", ComErrorTokens.OpenWithUnsavedChanges)]
    [InlineData("in the reading pane", ComErrorTokens.OpenInReadingPane)]
    [InlineData("in a window that gives no answer", ComErrorTokens.WindowsNotRead + ":COMException 0x80004005")]
    [InlineData("in a window without changes", null)]
    public void ADraftTheUserMayBeWritingIn_IsNotThrownAway(string open, string? refusal)
    {
        StandInMailItem draft = _mailbox.Drafts.Put();
        switch (open)
        {
            case "in the reading pane":
                _outlook.Explorers.All.Add(new StandInWindow(StandInOutlook.OnTheScreen) { ActiveInlineResponse = draft.Again() });
                break;
            case "in a window that gives no answer":
                _outlook.Inspectors.All.Add(new StandInWindow(StandInOutlook.OnTheScreen) { GivesNoAnswer = true });
                break;
            default:
                _outlook.OpenInAWindow(draft).Saved = refusal == null;
                break;
        }

        ComDraftDiscardResult? discarded = _session.TryDiscardDraft(draft.EntryID, _mailbox.StoreID, out string? error);

        Assert.Equal(refusal, error);
        Assert.Equal(refusal == null, discarded != null);
        Assert.Equal(refusal == null ? ["Delete"] : [], draft.Done);
    }

    // ------------------------------------------------------------------ moving

    [Theory]
    [InlineData("received", null)]
    [InlineData("a draft", null)]
    [InlineData("a draft open with changes", ComErrorTokens.OpenWithUnsavedChanges)]
    [InlineData("waiting in the Outbox", ComErrorTokens.WaitsInOutbox)]
    [InlineData("left in the Outbox", null)]
    public void AMailThatHasToStayWhereItIs_IsNotMoved(string what, string? refusal)
    {
        StandInMailFolder target = _mailbox.Add("Projects");
        StandInMailItem mail = (what.EndsWith("the Outbox", StringComparison.Ordinal) ? _mailbox.Outbox : what == "received" ? _mailbox.Inbox : _mailbox.Drafts).Put();
        mail.Sent = what == "received";
        mail.Submitted = what == "waiting in the Outbox";
        if (what == "a draft open with changes")
        {
            _outlook.OpenInAWindow(mail).Saved = false;
        }

        ComMoveItemResult? moved = _session.TryMoveItemToFolder(mail.EntryID, _mailbox.StoreID, target.EntryID, out string? error, anyClass: true);

        Assert.Equal(refusal, error);
        Assert.Equal(refusal == null, moved != null);
        Assert.Equal(refusal == null ? [mail] : [], target.Held);
    }

    /// <summary>What is not known of it can be the reason why it has to stay: the next call may know it.</summary>
    [Theory]
    [InlineData("a window gives no answer", ComErrorTokens.WindowsNotRead + ":COMException 0x80004005", "Nothing was moved")]
    [InlineData("the Outbox does not read", SpecialFolderGuards.TargetGuardUnreadable, "Nothing was moved")]
    public void AMailThatMayHaveToStay_IsNotMovedUntilThatIsKnown(string what, string refusal, string said)
    {
        StandInMailFolder target = _mailbox.Add("Projects");
        StandInMailItem mail = (what == "the Outbox does not read" ? _mailbox.Outbox : _mailbox.Drafts).Put();
        if (what == "the Outbox does not read")
        {
            mail.Submitted = true;
            _mailbox.OutboxDoesNotRead = 1;
        }
        else
        {
            _outlook.Inspectors.All.Add(new StandInWindow(StandInOutlook.OnTheScreen) { GivesNoAnswer = true });
        }

        Assert.Null(_session.TryMoveItemToFolder(mail.EntryID, _mailbox.StoreID, target.EntryID, out string? error));

        Assert.Equal(refusal, error);
        Assert.Empty(mail.Done);
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome(error));
        Assert.Contains(said, MailService.DescribeMoveFailure(error, "Projects"), StringComparison.Ordinal);

        // A mail that came in, or a draft that was not handed on, is none that the Outbox sends.
        if (what == "the Outbox does not read")
        {
            StandInMailItem draft = _mailbox.Drafts.Put();
            _mailbox.OutboxDoesNotRead = 0;
            Assert.NotNull(_session.TryMoveItemToFolder(draft.EntryID, _mailbox.StoreID, target.EntryID, out _));
        }
    }

    // ------------------------------------------------------------------ showing

    /// <summary>The draft is in the mailbox, whatever its window does.</summary>
    [Fact]
    public void ADraftThatOutlookDoesNotShow_IsNoFailure()
    {
        Assert.False(OutlookComSession.ShowDraft(new object()));
    }
}
