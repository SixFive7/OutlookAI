// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The server's number of items per folder against Outlook's. Where the server has more, mail is missing on this PC, and a search
/// must not answer as if it had seen all. A folder that was whole once is not asked about again for a day, and a number that nobody
/// gave says nothing.
/// </summary>
public sealed class ServerCountsTests
{
    private const string Store = "0A";
    private static readonly DateTime Noon = new(2026, 12, 28, 12, 0, 0, DateTimeKind.Utc);
    private readonly ServerCounts _counts = new();

    [Fact]
    public void AsManyHereAsOnTheServer_IsWhole_AndIsNotAskedAgainForADay()
    {
        OutlookFolderCount[] here = { Here("Inbox", 1, 40), Here("Inbox/2025", 2, 7) };
        Assert.False(_counts.WasWhole(Store, here, wholeMailbox: true, Noon));

        Assert.Empty(_counts.Take(Store, here, wholeMailbox: true, staysHere: true, Answer(There("Inbox", 1, 40), There("Inbox/2025", 2, 7)), Noon, out _)!);

        Assert.True(_counts.WasWhole(Store, here, wholeMailbox: true, Noon.AddDays(1).AddTicks(-1)));
        Assert.True(_counts.WasWhole(Store, here[1..], wholeMailbox: false, Noon.AddHours(1)));
        Assert.False(_counts.WasWhole(Store, here, wholeMailbox: true, Noon.AddDays(1)));
        Assert.False(_counts.WasWhole("0B", here, wholeMailbox: true, Noon));
        Assert.False(_counts.WasWhole(Store, here.Append(Here("New", 3, 1)).ToArray(), wholeMailbox: true, Noon));
    }

    [Fact]
    public void WhatTheServerHasMore_IsNamedFolderByFolder_AndMoreHereMakesUpForNothing()
    {
        IReadOnlyList<ServerShortFolder> found = _counts.Take(
            Store,
            new[] { Here("Inbox", 1, 1), Here("Sent Items", 2, 32), Here("Drafts", 3, 5) },
            wholeMailbox: true, staysHere: true,
            Answer(There("Inbox", 1, 21), There("Sent Items", 2, 32), There("Drafts", 3, 1)),
            Noon, out _)!;

        ServerShortFolder inbox = Assert.Single(found);
        Assert.Equal(("Inbox", 1L, 21L, 20L, true), (inbox.Path, inbox.Here, inbox.OnServer, inbox.Missing, inbox.IsInOutlook));
        Assert.False(_counts.WasWhole(Store, new[] { Here("Inbox", 1, 1) }, wholeMailbox: false, Noon));
        Assert.True(_counts.WasWhole(Store, new[] { Here("Sent Items", 2, 32), Here("Drafts", 3, 5) }, wholeMailbox: false, Noon));
    }

    [Fact]
    public void AFolderThatWasWhole_IsNotShortForTheNextMailTheServerHasFirst()
    {
        OutlookFolderCount[] here = { Here("Inbox", 1, 40) };
        Assert.Empty(_counts.Take(Store, here, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 1, 40)), Noon, out _)!);

        Assert.Empty(_counts.Take(Store, here, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 1, 41)), Noon.AddHours(2), out _)!);
        Assert.Single(_counts.Take(Store, here, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 1, 41)), Noon.AddDays(2), out _)!);
    }

    [Fact]
    public void WhereMailCanLeaveThisPcAgain_AFolderThatWasWholeIsShortAtOnce()
    {
        OutlookFolderCount[] here = { Here("Inbox", 1, 40) };
        Assert.Empty(_counts.Take(Store, here, wholeMailbox: false, staysHere: false, Answer(There("Inbox", 1, 40)), Noon, out _)!);

        Assert.Single(_counts.Take(Store, here, wholeMailbox: false, staysHere: false, Answer(There("Inbox", 1, 41)), Noon.AddHours(2), out _)!);
    }

    [Fact]
    public void AFolderOnTheServerAlone_CountsWhenTheWholeMailboxIsSearched_AndOnlyWhenItIsForMailAndShown()
    {
        ComServerFolders answer = Answer(
            There("Inbox", 1, 2), There("Old", 2, 9), There("Contacts", 3, 4, isMail: false), There("Settings", 4, 3, isHidden: true), There("Empty", 5, 0));
        OutlookFolderCount[] here = { Here("Inbox", 1, 2) };

        Assert.Empty(_counts.Take(Store, here, wholeMailbox: false, staysHere: true, answer, Noon, out _)!);
        ServerShortFolder old = Assert.Single(_counts.Take(Store, here, wholeMailbox: true, staysHere: true, answer, Noon, out _)!);
        Assert.Equal(("Old", 0L, 9L, false), (old.Path, old.Here, old.OnServer, old.IsInOutlook));
        Assert.False(_counts.WasWhole(Store, here, wholeMailbox: true, Noon));
        Assert.True(_counts.WasWhole(Store, here, wholeMailbox: false, Noon));
    }

    /// <summary>A folder of somebody else's mailbox can leave Outlook's list while its server still has it. Its mail is in no answer then.</summary>
    [Fact]
    public void AFolderThatWasWholeAndHasLeftOutlooksList_IsAskedAboutAtOnce_AndIsShortUntilItIsBackOrDeleted()
    {
        OutlookFolderCount[] both = { Here("Inbox", 1, 2), Here("Projects/2026", 2, 6) };
        OutlookFolderCount[] one = both[..1];
        ComServerFolders answer = Answer(There("Inbox", 1, 2), There("Projects/2026", 2, 6));
        Assert.Empty(_counts.Take(Store, both, wholeMailbox: true, staysHere: true, answer, Noon, out _)!);

        Assert.False(_counts.WasWhole(Store, one, wholeMailbox: true, Noon.AddMinutes(1)));
        Assert.True(_counts.WasWhole(Store, one, wholeMailbox: false, Noon.AddMinutes(1)));
        for (int time = 1; time <= 2; time++)
        {
            ServerShortFolder left = Assert.Single(_counts.Take(Store, one, wholeMailbox: true, staysHere: true, answer, Noon.AddMinutes(time), out _)!);
            Assert.Equal(("Projects/2026", 6L, false), (left.Path, left.Missing, left.IsInOutlook));
            Assert.False(_counts.WasWhole(Store, one, wholeMailbox: true, Noon.AddMinutes(time)));
        }

        // Back in the list, or deleted on the server too: nothing is missing, and nobody asks again that day.
        Assert.Empty(_counts.Take(Store, both, wholeMailbox: true, staysHere: true, answer, Noon.AddMinutes(3), out _)!);
        Assert.True(_counts.WasWhole(Store, both, wholeMailbox: true, Noon.AddMinutes(4)));
        Assert.Empty(_counts.Take(Store, one, wholeMailbox: true, staysHere: true, Answer(There("Inbox", 1, 2)), Noon.AddMinutes(5), out _)!);
        Assert.True(_counts.WasWhole(Store, one, wholeMailbox: true, Noon.AddMinutes(6)));
    }

    [Fact]
    public void WhatIsNoMailToBeFoundInTheMailbox_IsNotCompared()
    {
        OutlookFolderCount[] here =
        {
            Here("Inbox", 1, 2), new("Outbox", "Outbox", Id(2), 0, isOutbox: true), new("Sync Issues", "Sync Issues", Id(3), 1, isSyncIssues: true),
            new("Contacts", "Contacts", Id(4), 1, isMailFolder: false),
        };

        Assert.Empty(_counts.Take(Store, here, wholeMailbox: true, staysHere: true, Answer(There("Inbox", 1, 2), There("Outbox", 2, 1), There("Sync Issues", 3, 8), There("Contacts", 4, 9)), Noon, out _)!);
        Assert.True(_counts.WasWhole(Store, here, wholeMailbox: true, Noon));
    }

    [Fact]
    public void ANumberThatIsNotSaid_LeavesTheAnswerOpen()
    {
        Assert.Empty(_counts.Take(Store, new[] { Here("Inbox", 1, 2) }, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 1, null)), Noon, out bool everyNumber)!);
        Assert.False(everyNumber);
        Assert.Empty(_counts.Take(Store, new[] { Here("Inbox", 1, null) }, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 1, 2)), Noon, out everyNumber)!);
        Assert.False(everyNumber);
        Assert.False(_counts.WasWhole(Store, new[] { Here("Inbox", 1, 2) }, wholeMailbox: false, Noon));

        // What is known is said beside it, and a folder that has left Outlook's list is not forgotten for it.
        OutlookFolderCount[] both = { Here("Inbox", 1, 2), Here("Projects", 2, 6) };
        Assert.Empty(_counts.Take(Store, both, wholeMailbox: true, staysHere: true, Answer(There("Inbox", 1, 2), There("Projects", 2, 6)), Noon, out everyNumber)!);
        Assert.True(everyNumber);
        ComServerFolders unsaid = Answer(There("Inbox", 1, 2), There("Projects", 2, null), There("Old", 3, 9));
        ServerShortFolder old = Assert.Single(_counts.Take(Store, both[..1], wholeMailbox: true, staysHere: false, unsaid, Noon, out everyNumber)!);
        Assert.Equal(("Old", 9L, false), (old.Path, old.Missing, everyNumber));
        Assert.False(_counts.WasWhole(Store, both[..1], wholeMailbox: true, Noon));
    }

    [Fact]
    public void AServerThatGaveNoAnswer_IsLeftAloneForAWhile()
    {
        Assert.False(_counts.IsLeftAlone(Store, Noon));
        Assert.Null(_counts.Take(Store, new[] { Here("Inbox", 1, 2) }, wholeMailbox: true, staysHere: true, new ComServerFolders(Array.Empty<ComServerFolder>(), "OpenMsgStore answered 0x80040115"), Noon, out _));

        Assert.True(_counts.IsLeftAlone(Store, Noon + ServerCounts.AskAgainAfter - TimeSpan.FromTicks(1)));
        Assert.False(_counts.IsLeftAlone(Store, Noon + ServerCounts.AskAgainAfter));
        Assert.Empty(_counts.Take(Store, new[] { Here("Inbox", 1, 2) }, wholeMailbox: true, staysHere: true, Answer(There("Inbox", 1, 2)), Noon.AddMinutes(1), out _)!);
        Assert.False(_counts.IsLeftAlone(Store, Noon.AddMinutes(2)));
    }

    [Fact]
    public void AFolderIsFoundByItsKey_AlsoUnderAnotherName_AndByItsPathOnlyWhereThereIsNoKey()
    {
        Assert.Single(_counts.Take(Store, new[] { Here("Renamed here", 1, 2) }, wholeMailbox: false, staysHere: true, Answer(There("Old name", 1, 3)), Noon, out _)!);

        // Another folder of the same name is not this one.
        Assert.Empty(_counts.Take(Store, new[] { Here("Inbox", 2, 2) }, wholeMailbox: false, staysHere: true, Answer(There("Inbox", 9, 50)), Noon, out _)!);
        Assert.Single(_counts.Take(Store, new[] { Here("Sent Items", 3, 2) }, wholeMailbox: false, staysHere: true, Answer(new ComServerFolder(null, "sent items", 3, true, false)), Noon, out _)!);
    }

    private static ComServerFolders Answer(params ComServerFolder[] folders) => new(folders, null);

    private static OutlookFolderCount Here(string path, byte number, long? items) => new(path, path.Split('/')[^1], Id(number), items);

    private static ComServerFolder There(string path, byte number, long? items, bool isMail = true, bool isHidden = false) => new(Key(number), path, items, isMail, isHidden);

    private static string Key(byte number) => new string('0', 42) + number.ToString("X2", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>An Exchange folder's id: 22 bytes, the 22 the server knows too, and two zero bytes.</summary>
    private static string Id(byte number) => new string('1', 44) + Key(number) + "0000";
}
