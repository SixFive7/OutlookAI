// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook can answer a move with an error, as with <c>0x80040119</c> in an Exchange mailbox. Where the mail is after it says
/// whether it was moved, and only a mail that is seen in neither folder leaves that unknown.
/// </summary>
public sealed class FailedMoveTests
{
    private const int ExtendedError = unchecked((int)0x80040119);

    private readonly StandInStore _store = new("alice@example.com");
    private readonly StandInFolder _projects;
    private readonly StandInItem _mail;

    public FailedMoveTests()
    {
        _projects = _store.Root.Add("Projects", 0);
        _mail = _store.Inbox.Put("A subject", "IPM.Note");
    }

    [Fact]
    public void AMailThatIsStillInItsFolder_WasNotMoved_AndIsNotMovedASecondTime()
    {
        _mail.MovedAs = _ => throw Fails();

        Assert.Null(Move(out string? error));

        Assert.Equal("NotMoved:COMException 0x80040119", error);
        Assert.Equal((_store.Inbox, 1), (_mail.Folder, _mail.Moves));
    }

    [Fact]
    public void AMailThatLiesInTheTarget_WasMoved_AndTheAnswerHasItsId()
    {
        _mail.MovedAs = target =>
        {
            _mail.Put(target);
            throw Fails();
        };

        ComMoveItemResult moved = Move(out string? error)!;

        Assert.Null(error);
        Assert.Equal(
            (_mail.EntryID, _mail.EntryID, "Inbox", _store.Inbox.EntryID, "Projects", _projects.EntryID),
            (moved.OldEntryId, moved.NewEntryId, moved.FromFolderPath, moved.FromFolderEntryId, moved.ToFolderPath, moved.ToFolderEntryId));
        Assert.Equal(1, _mail.Moves);
    }

    public static TheoryData<string> NotSeen => new() { "it has another id", "it is in a third folder", "it is gone for good", "its folder does not say which it is" };

    [Theory]
    [MemberData(nameof(NotSeen))]
    public void AMailThatIsSeenInNeither_LeavesItUnknown(string how)
    {
        _mail.MovedAs = target =>
        {
            switch (how)
            {
                case "it has another id":
                    _store.Inbox.Held.Remove(_mail);
                    _ = target.Put("A subject", "IPM.Note");
                    break;
                case "it is in a third folder":
                    _mail.Put(_store.DeletedItems);
                    break;
                case "it is gone for good":
                    _mail.Delete();
                    _mail.Delete();
                    break;
                default:
                    _store.Session.Breaks = true;
                    break;
            }

            throw Fails();
        };

        Assert.Null(Move(out string? error));

        Assert.Equal("COMException 0x80040119", error);
        Assert.Equal(MutationOutcome.Unknown, MailService.MoveFailureOutcome(error));
        Assert.Contains("WHETHER THE MOVE TOOK EFFECT IS UNKNOWN", MailService.DescribeMoveFailure(error, "Projects"), StringComparison.Ordinal);
    }

    /// <summary>
    /// Outlook moved the mail and gave it back, so what became of it is known, whatever the old id still opens: a cached Exchange
    /// mailbox goes on showing the mail in its old folder for a moment.
    /// </summary>
    [Theory]
    [InlineData(1)]
    [InlineData(int.MaxValue)]
    public void AMovedMailThatDoesNotGiveItsNewId_WasMovedAllTheSame(int timesUnread)
    {
        StandInItem? there = null;
        _mail.MovedAs = target =>
        {
            there = target.Put("A subject", "IPM.Note");
            there.IdDoesNotRead = timesUnread;
            return there;
        };

        ComMoveItemResult? moved = Move(out string? error);

        Assert.Null(error);
        Assert.Equal(("Inbox", "Projects"), (moved?.FromFolderPath, moved?.ToFolderPath));
        there!.IdDoesNotRead = 0;
        Assert.Equal(timesUnread == 1 ? there.EntryID : null, moved!.NewEntryId);
    }

    [Fact]
    public void AMoveWithoutAnError_IsNotLookedAfter()
    {
        _store.Session.Breaks = true;

        Assert.Equal("Projects", Move(out string? error)!.ToFolderPath);

        Assert.Null(error);
        Assert.Equal(_projects, _mail.Folder);
    }

    [Fact]
    public void AFailureAheadOfTheMove_IsTheCallers_AndNothingWasMoved()
    {
        _projects.PathFails = true;

        Assert.Throws<COMException>(() => Move(out _));

        Assert.Equal((_store.Inbox, 0), (_mail.Folder, _mail.Moves));
    }

    [Fact]
    public void WhatTheAnswerSays_OfAMailThatWasNotMoved()
    {
        const string Error = "NotMoved:COMException 0x80040119";

        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome(Error));
        Assert.StartsWith(
            "Outlook answered the move with an error (COMException 0x80040119). Nothing was moved: the mail is still in its folder, with the same "
            + "EntryID. The same call can be sent again.",
            MailService.DescribeMoveFailure(Error, "Projects"), StringComparison.Ordinal);
    }

    private static COMException Fails() => new("The messaging interface has returned an unknown error.", ExtendedError);

    private ComMoveItemResult? Move(out string? error)
    {
        object? item = _mail;
        return OutlookComSession.ExecuteMove(
            _store.Session, ref item, _projects, _mail.EntryID,
            new OutlookComSession.MoveOrigin(_store.Inbox.FolderPath, _store.Inbox.EntryID, _store.DisplayName, _store.StoreID), out error);
    }
}
