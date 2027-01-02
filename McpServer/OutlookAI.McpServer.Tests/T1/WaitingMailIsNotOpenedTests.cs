// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A program that opens a mail in the Outbox can stop it from being sent. So what reads conversations and new mail asks the list of
/// that folder first, and opens nothing where it cannot tell what waits. On an Outlook in memory (<see cref="StandInOutlook"/>),
/// which notes every item it was asked to open.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class WaitingMailIsNotOpenedTests : IDisposable
{
    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Unspecified);

    private readonly StandInOutlook _outlook = new();
    private readonly StandInMailbox _mailbox;
    private readonly OutlookComSession _session;
    private readonly StandInMailItem _waiting;
    private readonly StandInMailItem _arrived;

    public WaitingMailIsNotOpenedTests()
    {
        _mailbox = _outlook.AddMailbox("me@example.com");
        _waiting = _mailbox.Outbox.Put("it waits");
        _arrived = _mailbox.Inbox.Put("it came in");
        _arrived.Conversation = new StandInConversation((_arrived, Noon), (_waiting, Noon.AddHours(1)));
        _session = _outlook.Session();
    }

    public void Dispose() => _session.Dispose();

    private ComConversation? ConversationOf(StandInMailItem mail, out string? error, string? store = null, int most = 25) =>
        _session.TryGetConversationItems(mail.EntryID, store ?? _mailbox.StoreID, most, out error);

    private ComSweepResult NewMailIn(StandInMailFolder folder) =>
        _session.SweepFoldersNewerThan(DateTime.UnixEpoch, 100, includeBodies: false, onlyStore: null, folderEntryId: folder.Id);

    // ================================================================ the conversation of a mail

    [Fact]
    public void TheMailThatWasAskedAbout_IsNotOpened_WhenItWaits()
    {
        Assert.Null(ConversationOf(_waiting, out string? error));

        Assert.Equal(ComErrorTokens.WaitsInOutbox, error);
        Assert.Empty(_outlook.Profile.Opened);
    }

    [Fact]
    public void WhereItCannotBeToldWhatWaits_NothingIsOpened()
    {
        // The mailbox is not known.
        Assert.Null(_session.TryGetConversationItems(_arrived.EntryID, null, 25, out string? error));
        Assert.Equal(ComConversation.OutboxNotRead, error);

        _mailbox.DoNotOpen.Add(SpecialFolders.OlFolderOutbox);
        Assert.Null(ConversationOf(_arrived, out error));
        Assert.Equal(ComConversation.OutboxNotRead, error);

        // A row without an id can be that of any member.
        _mailbox.DoNotOpen.Clear();
        _mailbox.Outbox.RowWithoutId = _waiting;
        Assert.Null(ConversationOf(_arrived, out error));
        Assert.Equal(ComConversation.OutboxNotRead, error);

        Assert.Empty(_outlook.Profile.Opened);
    }

    [Fact]
    public void AMemberThatWaits_IsLeftOut_AndTheOthersAreRead()
    {
        ComConversation? found = ConversationOf(_arrived, out string? error);

        Assert.Null(error);
        Assert.Equal("it came in", Assert.Single(found!.Members).Subject);
        Assert.DoesNotContain(_waiting.EntryID, _outlook.Profile.Opened);
    }

    /// <summary>What somebody sends from a shared mailbox waits in an Outbox of their own, so that mailbox does not need one.</summary>
    [Fact]
    public void ASharedMailboxWithoutAnOutbox_IsReadAsEver()
    {
        StandInMailbox shared = _outlook.AddMailbox("Sales");
        shared.ExchangeStoreType = StoreTypes.DelegateMailbox;
        shared.DoNotOpen.Add(SpecialFolders.OlFolderOutbox);
        StandInMailItem order = shared.Inbox.Put("an order");

        Assert.Equal("an order", Assert.Single(ConversationOf(order, out _, shared.StoreID)!.Members).Subject);
        Assert.Equal("an order", Assert.Single(NewMailIn(shared.Inbox).Items).Subject);
    }

    /// <summary>One without a date in Outlook's list can be new or old, and takes no place from one that has a date.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AMemberWithoutADate_DoesNotKeepTheNewestOut(bool theOneWithoutComesFirst)
    {
        StandInMailItem old = _mailbox.Inbox.Put("the old one"), newest = _mailbox.Inbox.Put("the newest one");
        (old.ReceivedTime, newest.ReceivedTime) = (Noon.AddDays(-9), Noon);
        (StandInMailItem, DateTime?)[] members = { (old, null), (newest, Noon) };
        old.Conversation = new StandInConversation(theOneWithoutComesFirst ? members : members.Reverse().ToArray());

        ComConversation found = ConversationOf(old, out _, most: 1)!;

        Assert.Equal(("the newest one", true), (Assert.Single(found.Members).Subject, found.More));
    }

    // ================================================================ the new mail of one folder

    /// <summary>A folder is asked for by its id, and whether it is the Outbox is a question of its own.</summary>
    [Theory]
    [InlineData("the mailbox does not give its Outbox")]
    [InlineData("the folder does not say its id again")]
    public void TheNewMailOfAFolderThatCanBeTheOutbox_IsNotOpened(string what)
    {
        if (what == "the mailbox does not give its Outbox")
        {
            _mailbox.DoNotOpen.Add(SpecialFolders.OlFolderOutbox);
        }
        else
        {
            // It says it when the folder is opened, and when the mailbox is asked for its Outbox.
            _mailbox.Outbox.IdAnswers = 2;
        }

        ComSweepResult found = NewMailIn(_mailbox.Outbox);

        Assert.Empty(_outlook.Profile.Opened);
        Assert.Equal(_mailbox.DoNotOpen.Count == 0 ? new[] { "it waits" } : Array.Empty<string>(), found.Items.Select(m => m.Subject));
        Assert.Equal(_mailbox.DoNotOpen.Count, found.FoldersSkipped);
    }
}
