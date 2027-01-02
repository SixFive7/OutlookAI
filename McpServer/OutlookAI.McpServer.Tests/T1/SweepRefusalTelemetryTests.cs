// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>sweep.sortRefusedFolders</c> counts the folders that Outlook refused to sort in the check of new mail. It is the
/// only sign that <c>Table.Sort</c> does not work in somebody's mailbox: without the sort, the cap on mails per folder
/// cuts an arbitrary part of the new mail. Zero means healthy, and a counter that nobody fills is zero too, so every
/// step from the decision to the answer is held here.
/// <para>
/// No Outlook is used. What is private in <see cref="OutlookComSession"/> is reached by reflection, and a new name
/// there fails with a message that says so.
/// </para>
/// </summary>
public sealed class SweepRefusalTelemetryTests
{
    // ============================================================ the refusal decision itself

    /// <summary>
    /// A refusal is a column that Outlook put on the table and then would not sort by. A table that does not take the
    /// column was never asked to sort: counting it would give a number above zero in healthy mailboxes.
    /// </summary>
    [Theory]
    [InlineData(true, false, true)]   // the column went on, and the sort failed
    [InlineData(true, true, false)]   // sorted
    [InlineData(false, false, false)] // no column, so no sort was asked for
    [InlineData(false, true, false)]  // cannot happen, because a sort needs its column
    public void ARefusal_IsAColumnThatWentOnAndASortThatDidNot(bool columnAdded, bool sortApplied, bool expected)
    {
        Assert.Equal(expected, OutlookComSession.SweepSortWasRefused(columnAdded, sortApplied));
    }

    // ================================================================== counting the refusals

    /// <summary>
    /// The counter goes up by a refusal and by nothing else.
    /// </summary>
    [Theory]
    [InlineData(0, false, 0)]
    [InlineData(0, true, 1)]
    [InlineData(4, false, 4)]
    [InlineData(4, true, 5)]
    public void TheCount_RisesByOne_OnlyOnARefusal(int before, bool sortRefused, int expected)
    {
        Assert.Equal(expected, OutlookComSession.AddSortRefusal(before, sortRefused));
    }

    /// <summary>
    /// It counts folders and is no yes or no: a refusal in every folder of every store has another cause than one in a
    /// single folder.
    /// </summary>
    [Fact]
    public void TheCount_AccumulatesOverFolders()
    {
        int count = 0;
        for (int i = 0; i < 7; i++)
        {
            count = OutlookComSession.AddSortRefusal(count, sortRefused: true);
        }

        Assert.Equal(7, count);
    }

    /// <summary>
    /// The two together, as the check uses them.
    /// </summary>
    [Theory]
    [InlineData(true, false, 1)]
    [InlineData(true, true, 0)]
    [InlineData(false, false, 0)]
    public void OneFolder_IsCountedForARefusalAndForNothingElse(bool columnAdded, bool sortApplied, int expected)
    {
        Assert.Equal(
            expected,
            OutlookComSession.AddSortRefusal(0, OutlookComSession.SweepSortWasRefused(columnAdded, sortApplied)));
    }

    // ============================================================== the tally reaches the result

    /// <summary>
    /// Every counter reaches the result under its own name. All values differ, so that two that changed places fail.
    /// </summary>
    [Fact]
    public void TheBuilder_CarriesEveryCounterOffTheTally()
    {
        object tally = NewTally();
        Set(tally, "Failed", 3);
        Set(tally, "RowsUnreadable", 5);
        Set(tally, "SortRefused", 7);
        Capped(tally, "ItemCapped").Add("alice@example.com/Inbox");
        Capped(tally, "StoppedEarly").Add("0B");
        Capped(tally, "ReadWhole").Add("0A");
        Capped(tally, "StoresRead").Add("0C");
        Capped(tally, "DraftsNotRead").Add("0D");

        ComSweepResult result = Build(
            tally,
            items: new[] { Brief("AAA"), Brief("BBB") },
            sweptFolders: new[] { "alice@example.com/Inbox", "alice@example.com/Sent Items" },
            foldersSkipped: 13,
            foldersAbsent: 17);

        Assert.Equal(3, result.FoldersFailed);
        Assert.Equal(5, result.RowsUnreadable);
        Assert.Equal(7, result.SortRefusedFolders);
        Assert.Equal(13, result.FoldersSkipped);
        Assert.Equal(17, result.FoldersAbsent);
        Assert.Equal(2, result.Items.Count);
        Assert.Equal(new[] { "alice@example.com/Inbox" }, result.ItemCappedFolders);
        Assert.Equal(new[] { "0B" }, result.FoldersStoppedEarly);
        Assert.Equal(new[] { "0A" }, result.FoldersReadWhole);
        Assert.Equal(new[] { "0C" }, result.StoresRead);
        Assert.Equal(new[] { "0D" }, result.DraftsNotRead);
    }

    /// <summary>
    /// A folder whose reading stopped before its end, at the cap or in time, was read from its newest mail down to
    /// where it stopped, if Outlook sorted it. In one that was not sorted nobody knows which mails are missing: the
    /// mails read are given back, and the folder counts as not read. The folders beside it are not touched.
    /// </summary>
    [Fact]
    public void AFolderThatStoppedEarly_WasReadOnlyWhereItWasSorted()
    {
        object tally = NewTally();
        List<ComMailBrief> read = new() { Brief("AAA") };
        Assert.Equal("ItemCapped", Stop("ItemCapped", readBefore: 1, sorted: true, "0A", "BBB"));
        Assert.Equal("Failed", Stop("ItemCapped", readBefore: 2, sorted: false, "0B", "CCC"));
        Assert.Equal("Failed", Stop("OutOfTime", readBefore: 2, sorted: false, "0C", "DDD"));
        Assert.Equal("OutOfTime", Stop("OutOfTime", readBefore: 2, sorted: true, "0D", "EEE"));
        Assert.Equal(new[] { "AAA", "BBB", "EEE" }, read.Select(m => m.EntryId));
        Assert.Equal(new[] { "0A", "0D" }, Capped(tally, "StoppedEarly"));

        string? Stop(string why, int readBefore, bool sorted, string folder, string mail)
        {
            read.Add(Brief(mail));
            MethodInfo method = typeof(OutlookComSession).GetMethod("StopEarly", BindingFlags.NonPublic | BindingFlags.Static)
                ?? throw new InvalidOperationException("OutlookComSession.StopEarly is gone or renamed; move this test with it.");
            object outcome = Enum.Parse(method.GetParameters()[0].ParameterType, why);
            return method.Invoke(null, new[] { outcome, read, readBefore, sorted, folder, tally })?.ToString();
        }
    }

    /// <summary>
    /// A count of zero stays zero. The answer leaves the field out then (<c>MailService.ApplySweepCounters</c>).
    /// </summary>
    [Fact]
    public void TheBuilder_ReportsZeroOnlyWhenTheTallyCountedNothing()
    {
        Assert.Equal(0, Build(NewTally()).SortRefusedFolders);
    }

    /// <summary>
    /// The number of folders is counted from the list, so the two cannot differ.
    /// </summary>
    [Fact]
    public void TheBuilder_CountsTheFolderLabelsItWasGiven()
    {
        ComSweepResult result = Build(
            NewTally(),
            sweptFolders: new[] { "a/Inbox", "a/Sent Items", "b/Inbox" },
            foldersSkipped: 2,
            foldersAbsent: 1);

        Assert.Equal(3, result.FoldersSwept);
        Assert.Equal(3, result.SweptFolders.Count);
    }

    // ================================================================================ harness

    private static ComMailBrief Brief(string entryId)
    {
        return new ComMailBrief(
            entryId: entryId,
            storeDisplayName: "alice@example.com",
            storeId: "store-alice",
            folderName: "Inbox",
            folderKind: "inbox",
            subject: "a swept item",
            senderName: "Bob",
            senderAddress: "bob@example.com",
            receivedTime: new DateTime(2026, 8, 24, 9, 0, 0, DateTimeKind.Utc),
            isRead: true,
            hasAttachments: false,
            sizeBytes: 2048,
            body: null);
    }

    private static Type TallyType()
    {
        return typeof(OutlookComSession).GetNestedType("SweepTally", BindingFlags.NonPublic)
            ?? throw new InvalidOperationException(
                "OutlookComSession.SweepTally is gone or renamed. It is the sweep's counter bag, and the builder "
                + "these tests pin maps it onto ComSweepResult; if it moved, move these tests with it.");
    }

    private static object NewTally()
    {
        return Activator.CreateInstance(
            TallyType(),
            BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public,
            null,
            new object?[] { 0 },
            null)
            ?? throw new InvalidOperationException("SweepTally could not be constructed.");
    }

    private static PropertyInfo Property(object tally, string name)
    {
        return tally.GetType().GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public)
            ?? throw new InvalidOperationException(
                "SweepTally." + name + " is gone or renamed - so the counter it fed no longer reaches the result, "
                + "and nothing else in this suite would have said so.");
    }

    private static void Set(object tally, string name, int value) => Property(tally, name).SetValue(tally, value);

    private static ICollection<string> Capped(object tally, string name)
    {
        return (ICollection<string>?)Property(tally, name).GetValue(tally)
            ?? throw new InvalidOperationException("SweepTally." + name + " was null.");
    }

    private static ComSweepResult Build(
        object tally,
        IReadOnlyList<ComMailBrief>? items = null,
        IReadOnlyList<string>? sweptFolders = null,
        int foldersSkipped = 0,
        int foldersAbsent = 0)
    {
        MethodInfo method =
            typeof(OutlookComSession).GetMethod("BuildSweepResult", BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new InvalidOperationException(
                "OutlookComSession.BuildSweepResult is gone or renamed. It is the ONE mapping from a finished "
                + "sweep's counters to the result a caller reads; if it moved, move these tests with it rather "
                + "than deleting them - two copies of that mapping is what they exist to prevent.");

        object?[] args =
        {
            tally,
            items ?? Array.Empty<ComMailBrief>(),
            sweptFolders ?? Array.Empty<string>(),
            foldersSkipped,
            foldersAbsent,
        };

        return (ComSweepResult?)method.Invoke(null, args)
            ?? throw new InvalidOperationException("BuildSweepResult returned null.");
    }
}
