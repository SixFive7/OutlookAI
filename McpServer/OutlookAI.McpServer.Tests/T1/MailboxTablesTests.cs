// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The rows of a mailbox's own table of folders, as folders and as the count of its mail: what a row does not say is not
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
            // The one below stands first: the order of the table says nothing.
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

    /// <summary>
    /// The folder's true place is not known, so this is no answer and Outlook is asked, folder by folder.
    /// </summary>
    [Fact]
    public void AFolderInOneThatIsNotInTheTable_IsNotPutAtTheTop()
    {
        Assert.Throws<InvalidOperationException>(() => MailboxTables.FoldersIn(new[] { Row(1, 9, "Inbox", 1), Row(3, above: 2, "Below a folder that is not there", 1) }, Top));

        object?[] withoutParent = Row(3, 9, "Somewhere", 1);
        withoutParent[1] = null;
        Assert.Throws<InvalidOperationException>(() => MailboxTables.FoldersIn(new[] { Row(1, 9, "Inbox", 1), withoutParent }, Top));
    }

    /// <summary>
    /// An Exchange mailbox gives the folders of every depth at once, a data file only those right below.
    /// </summary>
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
    /// The table of an Exchange mailbox gives an id that is good for the session alone and one that lasts, which is
    /// Outlook's. Where it gives none that lasts, Outlook is asked for the mailbox: mail read from a folder without an
    /// id counts for no folder.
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

    /// <summary>
    /// The list of a shared mailbox is its server's. The number of a folder that Outlook's copy holds is the copy's,
    /// which has a mail that was filed there a moment ago, and one that the copy does not say is not known. The number
    /// of a folder that the copy does not hold is the one its table read from the server.
    /// </summary>
    [Fact]
    public void OfASharedMailbox_TheListIsTheServers_AndEachNumberThatOfTheCopy()
    {
        List<TableFolder> folders = SharedFolders();

        SharedCopy copy = new() { Numbers = { [1] = 5, [2] = 0, [3] = null } };
        copy.Compare(folders);

        Assert.Equal(
            new (string, long?, bool?)[] { ("Postvak IN", 5, true), ("Postvak IN/2025", 0, true), ("Contactpersonen", null, true), ("Contactpersonen/Van Exchange", 9, false), ("Openbaar", 6, false) },
            folders.Select(f => (f.Path, f.Items, f.IsHere)));
    }

    /// <summary>
    /// The copy says which folders it has at the top and in each folder it holds. Where they are not the server's, the
    /// list does not count: a folder made here a moment ago would be passed over, and one that Outlook does not list
    /// would stand for one it does. The contacts are not asked when they hold a folder that the copy does not have,
    /// because that takes seconds.
    /// </summary>
    [Fact]
    public void OfASharedMailbox_TheListCounts_OnlyWhereTheCopyHasTheSameFolders()
    {
        SharedCopy same = new();
        same.Compare(SharedFolders());
        Assert.Equal(new byte[] { 9, 1, 2 }, same.Asked.Select(id => id[43]));
        Assert.Equal(new byte[] { 0, 1, 1 }, same.Asked.Select(id => id[0])); // below the top by the ids the copy gave

        Assert.Throws<InvalidOperationException>(() => new SharedCopy { Folders = { [9] = new byte[] { 1, 3, 5, 6 } } }.Compare(SharedFolders()));
        Assert.Throws<InvalidOperationException>(() => new SharedCopy { Folders = { [9] = new byte[] { 1, 3 } } }.Compare(SharedFolders()));
        Assert.Throws<InvalidOperationException>(() => new SharedCopy { Folders = { [9] = new byte[] { 1, 3, 6 } } }.Compare(SharedFolders()));
        Assert.Throws<InvalidOperationException>(() => new SharedCopy { Folders = { [2] = new byte[] { 6 } } }.Compare(SharedFolders()));

        SharedCopy whole = new() { Numbers = { [4] = 0 }, Folders = { [3] = new byte[] { 4, 6 } } };
        Assert.Throws<InvalidOperationException>(() => whole.Compare(SharedFolders()));
    }

    /// <summary>A folder without an id that lasts cannot be asked of the copy.</summary>
    [Fact]
    public void OfASharedMailbox_AFolderWithoutAnId_IsNoCount()
    {
        List<TableFolder> folders = SharedFolders();
        folders[1].EntryId = null;

        Assert.Throws<InvalidOperationException>(() => new SharedCopy().Compare(folders));
    }

    /// <summary>
    /// The Inbox names "Sync Issues", and Outlook a folder, by ids in other forms than the lasting one that the list has.
    /// </summary>
    [Fact]
    public void AFolderOfASharedMailbox_IsOneFolder_WhateverTheFormOfItsId()
    {
        Assert.Equal(SharedId(3), MailboxTables.OutlooksId(Convert.FromHexString(SharedId(9)), Convert.FromHexString(SharedId(3, "0180", "0200"))));

        ComFolderCounts counts = OutlookComSession.CountsOf(
            new MailboxTable(SharedFolders(), outbox: SharedId(5, "0180", "0100"), syncIssues: new[] { SharedId(1, "0180", "0200") }), 10)!;

        Assert.Equal(new[] { "Postvak IN", "Postvak IN/2025" }, counts.Folders.Where(f => f.IsSyncIssues).Select(f => f.Path));
        Assert.Equal("Openbaar", counts.Folders.Single(f => f.IsOutbox).Path);
    }

    private static string SharedId(byte folder, string kind = "0100", string end = "0000") => "0000000011111111222222223333333344444444" + kind + KeyOf(folder) + end;

    /// <summary>The server's list of a shared mailbox: ids for the session, and beside each the one that lasts.</summary>
    private static List<TableFolder> SharedFolders()
    {
        static object?[] Listed(object?[] row)
        {
            row[8] = Convert.FromHexString(SharedId(((byte[])row[0]!)[0]));
            return row;
        }

        return MailboxTables.FoldersIn(
            new[]
            {
                Listed(Row(1, 9, "Postvak IN", 4)), Listed(Row(2, 1, "2025", 7)), Listed(Row(3, 9, "Contactpersonen", 0, "IPF.Contact")),
                Listed(Row(4, 3, "Van Exchange", 9, "IPF.Contact", hidden: true)), Listed(Row(5, 9, "Openbaar", 4)),
            },
            Convert.FromHexString(SharedId(9)));
    }

    /// <summary>
    /// Outlook's copy of that mailbox: how many items each folder has that it holds, and which folders stand in each.
    /// Its tables name a folder by an id in a form of their own.
    /// </summary>
    private sealed class SharedCopy
    {
        internal Dictionary<byte, int?> Numbers { get; } = new() { [1] = 1, [2] = 1, [3] = 1 };

        internal Dictionary<byte, byte[]> Folders { get; } = new() { [9] = new byte[] { 5, 3, 1 }, [1] = new byte[] { 2 }, [2] = Array.Empty<byte>(), [3] = new byte[] { 4 } };

        internal List<byte[]> Asked { get; } = new();

        internal void Compare(List<TableFolder> folders) => MailboxTables.TakeWhatIsHere(
            folders,
            SharedId(9),
            id => Numbers.TryGetValue(id[43], out int? items) ? new object?[] { items } : null,
            id =>
            {
                Asked.Add(id);
                return Folders[id[43]].Select(f => new object?[] { Convert.FromHexString("01" + SharedId(f, "0080", "0200")[2..]), f + 1 }).ToArray();
            });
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
    public void AFolderWhoseNameBeginsLikeSyncIssues_IsNotInIt()
    {
        // At the top of the mailbox stands a folder with the one name "Sync Issues/Projects". Its path reads as if it stood in the other.
        ComFolderCounts counts = OutlookComSession.CountsOf(
            Table(new[] { Row(1, 9, "Sync Issues", 0), Row(2, 1, "Conflicts", 2), Row(3, 9, "Sync Issues/Projects", 3) }, outbox: null, syncIssues: new[] { "01" }), 10)!;

        Assert.Equal(new[] { true, true, false }, counts.Folders.OrderBy(f => f.EntryId, StringComparer.Ordinal).Select(f => f.IsSyncIssues));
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
