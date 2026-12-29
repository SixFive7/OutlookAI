using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The rows of a mailbox's own table of folders as folders, and as the count of it (question 260): what a row does not have is not
/// known, and never 0.
/// </summary>
public sealed class MailboxTablesTests
{
    private static readonly byte[] Top = { 9 };

    [Fact]
    public void ARow_BecomesAFolder_WithItsPathItsIdAndItsKey()
    {
        List<TableFolder> folders = MailboxTables.FoldersIn(new[]
        {
            // The one below stands first: the table's order says nothing.
            Row(2, above: 1, "2025", 7),
            Row(1, above: 9, "Inbox", 40),
        }, Top);

        Assert.Equal(new[] { "Inbox", "Inbox/2025" }, folders.Select(f => f.Path));
        Assert.Equal(new[] { "Inbox", "2025" }, folders.Select(f => f.Name));
        Assert.Equal(new[] { "01", "02" }, folders.Select(f => f.EntryId));
        Assert.Equal(new[] { KeyOf(1), KeyOf(2) }, folders.Select(f => f.Key));
        Assert.Equal(new long?[] { 40, 7 }, folders.Select(f => f.Items));
        Assert.All(folders, f => Assert.True(f.IsMailFolder && !f.IsHidden));
    }

    [Fact]
    public void WhatTheTableDoesNotSay_IsNotKnown()
    {
        TableFolder folder = Assert.Single(MailboxTables.FoldersIn(new[] { new object?[9] }, Top));

        Assert.Null(folder.EntryId);
        Assert.Null(folder.Key);
        Assert.Null(folder.Items);
        Assert.Equal(string.Empty, folder.Path);
        Assert.True(folder.IsMailFolder);
        Assert.False(folder.IsHidden);
    }

    [Theory]
    [InlineData("IPF.Contact", false)]
    [InlineData("IPF.Appointment", false)]
    [InlineData("IPF.Note", true)]
    [InlineData("IPF.Imap", true)]
    public void WhichFoldersAreForMail_IsAsOutlookIsAsked(string containerClass, bool forMail)
    {
        Assert.Equal(forMail, MailboxTables.FoldersIn(new[] { Row(1, 9, "A", 1, containerClass) }, Top).Single().IsMailFolder);
    }

    [Fact]
    public void RowsThatLeadToNoTop_AreNoAnswer_SoThatNoFolderIsMissingUnseen()
    {
        Assert.Throws<InvalidOperationException>(() => MailboxTables.FoldersIn(new[] { Row(1, 9, "Inbox", 1), Row(2, above: 2, "Loop", 1) }, Top));
    }

    /// <summary>Its true place is not known, so Outlook is asked, folder by folder.</summary>
    [Fact]
    public void AFolderInOneThatIsNotInTheTable_IsNotPutAtTheTop()
    {
        Assert.Throws<InvalidOperationException>(() => MailboxTables.FoldersIn(new[] { Row(1, 9, "Inbox", 1), Row(3, above: 2, "Below a folder that is not there", 1) }, Top));

        object?[] withoutParent = Row(3, 9, "Somewhere", 1);
        withoutParent[1] = null;
        Assert.Throws<InvalidOperationException>(() => MailboxTables.FoldersIn(new[] { Row(1, 9, "Inbox", 1), withoutParent }, Top));
    }

    /// <summary>An Exchange mailbox gives the folders of every depth at once, a data file those right below alone.</summary>
    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 3)]
    public void FoldersThatDidNotComeAlong_AreAskedForByTheFolderThatHasThem(bool everyDepth, int questions)
    {
        object?[][] all =
        {
            Row(1, 9, "Inbox", 40, hasFolders: true), Row(2, 1, "2025", 7, hasFolders: true), Row(3, 2, "May", 3), Row(4, 9, "Drafts", 0),
        };
        List<string> asked = new();
        List<object?[]> rows = MailboxTables.RowsBelow(Top, id =>
        {
            asked.Add(Convert.ToHexString(id));
            return everyDepth ? all : all.Where(r => ((byte[])r[1]!).SequenceEqual(id)).ToArray();
        });

        Assert.Equal(questions, asked.Count);
        Assert.Equal(
            new[] { ("Inbox", 40L), ("Inbox/2025", 7), ("Inbox/2025/May", 3), ("Drafts", 0) },
            MailboxTables.FoldersIn(rows, Top).Select(f => (f.Path, f.Items!.Value)));
    }

    [Fact]
    public void AFolderThatDoesNotSayWhetherItHasFolders_IsAskedForThem()
    {
        object?[] silent = Row(1, 9, "Inbox", 40);
        silent[7] = null;
        object?[][] all = { silent, Row(2, 1, "2025", 7) };

        List<object?[]> rows = MailboxTables.RowsBelow(Top, id => all.Where(r => ((byte[])r[1]!).SequenceEqual(id)).ToArray());

        Assert.Equal(new[] { "Inbox", "Inbox/2025" }, MailboxTables.FoldersIn(rows, Top).Select(f => f.Path));
    }

    /// <summary>
    /// The table of an Exchange mailbox gives an id that is good for the session alone and one that lasts, which is Outlook's. Where it gives
    /// none that lasts, Outlook is asked for the mailbox: a mail read from a folder without an id is in no folder's number.
    /// </summary>
    [Fact]
    public void AFolderOfAnExchangeMailbox_GoesByTheIdThatLasts_AndWithoutOneTheTableIsNoCount()
    {
        byte[] top = Enumerable.Repeat((byte)0xAA, 46).ToArray();
        byte[] Lasting(byte of) => Enumerable.Repeat(of, 46).ToArray();
        object?[] Exchange(byte id, byte above, string name, byte[]? lasting)
        {
            object?[] row = Row(id, above, name, 1);
            row[8] = lasting;
            return row;
        }

        List<TableFolder> folders = MailboxTables.FoldersIn(new[] { Exchange(1, 9, "A", Lasting(1)), Exchange(2, 1, "B", Lasting(2)) }, top);
        Assert.Equal(new[] { ("A", Convert.ToHexString(Lasting(1))), ("A/B", Convert.ToHexString(Lasting(2))) }, folders.Select(f => (f.Path, f.EntryId!)));
        Assert.Equal(2, OutlookComSession.CountsOf(new MailboxTable(folders), 10)!.Folders.Count);

        List<TableFolder> without = MailboxTables.FoldersIn(new[] { Exchange(1, 9, "A", Lasting(1)), Exchange(2, 1, "B", new byte[] { 2, 2 }) }, top);
        Assert.Equal(new[] { Convert.ToHexString(Lasting(1)), null }, without.Select(f => f.EntryId));
        Assert.Null(OutlookComSession.CountsOf(new MailboxTable(without), 10));
    }

    [Fact]
    public void AFolderProgramsAreAskedNotToShow_IsCounted_BecauseOutlookGivesItLikeAnyOther()
    {
        MailboxTable table = Table(Row(1, 9, "Inbox", 40), Row(2, 9, "Settings", 5, hidden: true), Row(3, 2, "Below", 6));
        ComFolderCounts counts = OutlookComSession.CountsOf(table, 10)!;

        Assert.True(counts.AllRead);
        Assert.Equal(new[] { ("Inbox", 40L), ("Settings", 5), ("Settings/Below", 6) }, counts.Folders.Select(f => (f.Path, f.Items!.Value)));
        Assert.Equal(new[] { false, true, true }, table.Folders.Select(f => f.IsHidden));
        ComFolderCount inbox = counts.Folders[0];
        Assert.Equal(("Inbox", "01", true, false, false), (inbox.Name, inbox.EntryId, inbox.IsMailFolder, inbox.IsSyncIssues, inbox.IsOutbox));
    }

    [Fact]
    public void OutboxAndSyncIssues_AreKnownByTheirIds_WhateverTheirNames()
    {
        ComFolderCounts counts = OutlookComSession.CountsOf(
            Table(
                new[] { Row(1, 9, "Sync", 1), Row(2, 1, "Conflicten", 2), Row(3, 2, "Eigen map", 3), Row(4, 9, "Sync Issues", 4), Row(5, 9, "Postvak UIT", 5) },
                outbox: "05", syncIssues: new[] { "01", "02", "7F" }),
            10)!;

        // A folder that somebody put below one of them is one of them, and a mere namesake is not.
        Assert.Equal(new[] { "Sync", "Sync/Conflicten", "Sync/Conflicten/Eigen map" }, counts.Folders.Where(f => f.IsSyncIssues).Select(f => f.Path));
        Assert.Equal("Postvak UIT", counts.Folders.Single(f => f.IsOutbox).Path);
    }

    [Fact]
    public void ATableThatWasNotRead_OrThatIsTooLong_IsNoCount()
    {
        Assert.Null(OutlookComSession.CountsOf(MailboxTable.NotRead("no answer in 5 seconds"), 10));
        Assert.Null(OutlookComSession.CountsOf(Table(Row(1, 9, "A", 1), Row(2, 9, "B", 1)), 1));
        Assert.Equal(2, OutlookComSession.CountsOf(Table(Row(1, 9, "A", 1), Row(2, 9, "B", 1)), 2)!.Folders.Count);
    }

    private static MailboxTable Table(params object?[][] rows) => Table(rows, null, null);

    private static MailboxTable Table(object?[][] rows, string? outbox, string[]? syncIssues) => new(MailboxTables.FoldersIn(rows, Top), outbox, syncIssues);

    private static string KeyOf(byte id) => string.Concat(Enumerable.Repeat(id.ToString("X2", CultureInfo.InvariantCulture), 22));

    /// <summary>A folder whose id is this one byte, and whose key repeats it.</summary>
    private static object?[] Row(byte id, byte above, string name, int items, string containerClass = "IPF.Note", bool? hidden = null, bool hasFolders = false)
        => new object?[] { new[] { id }, new[] { above }, Enumerable.Repeat(id, 22).ToArray(), name, items, containerClass, hidden, hasFolders, null };
}
