// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How <c>discard_draft</c> finds the draft again in Deleted Items. A store that is not Exchange, such as a POP3 account's data
/// file, keeps an item's EntryID when it is deleted there, and is asked for that id first: the search by subject passes over the
/// old id, so it could find nothing, or an older discarded draft with the same subject. Exchange gives a new id, and there, or
/// where the kind of store cannot be read, only the search is used.
/// <para>
/// This reads the source, because the path needs a real Outlook; <c>T2/LiveUpdateDiscardTests</c> runs it.
/// </para>
/// </summary>
public sealed class DiscardReLocateTests
{
    [Fact]
    public void ANonExchangeStore_IsAskedForTheKeptIdBeforeAnyScan()
    {
        string body = SourceText.MemberBody(SourceText.Lines(CoreSource()), "private string? TryFindDiscardedCopy(", "        ", "OutlookComSession.cs");

        int guard = body.IndexOf("if (!exchangeStore)", StringComparison.Ordinal);
        int kept = body.IndexOf("TryKeptEntryIdInFolder(oldEntryId, deletedItemsEntryId)", StringComparison.Ordinal);
        int scan = body.IndexOf(".GetFolderFromID(deletedItemsEntryId)", StringComparison.Ordinal);

        Assert.True(scan >= 0, "the re-locate scan is no longer where this test reads it - it has stopped proving anything");
        Assert.True(guard >= 0 && kept > guard, "a non-Exchange store is no longer asked for the id it kept");
        Assert.True(kept < scan, "the kept id must be asked for before the scan, which excludes it");
    }

    [Fact]
    public void TheKeptIdCounts_OnlyWhenItOpensInDeletedItems()
    {
        // An id that still opens in another folder, such as Drafts, belongs to a draft that was not moved.
        string body = SourceText.MemberBody(SourceText.Lines(CoreSource()), "private string? TryKeptEntryIdInFolder(", "        ", "OutlookComSession.cs");

        Assert.Contains("GetItemFromID(entryId)", body, StringComparison.Ordinal);
        Assert.Contains("string.Equals(parentId, folderEntryId, StringComparison.OrdinalIgnoreCase)", body, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreOfUnknownKind_ReLocatesExactlyAsBefore()
    {
        // Where the kind cannot be read the store counts as Exchange: there the old id can still open for a moment.
        string text = CoreSource();

        Assert.Contains("bool exchangeStore = true;", text, StringComparison.Ordinal);
        Assert.Contains(
            "TryFindDiscardedCopy(deletedItemsEntryId, info.Subject, info.EntryId, exchangeStore)",
            text,
            StringComparison.Ordinal);
    }

    private static string CoreSource()
    {
        string testProjectDir = RepoPaths.TestProjectDir();

        // <repo>/McpServer/OutlookAI.McpServer.Tests/ -> <repo>/McpServer/OutlookAI.Core/Com/OutlookComSession.cs
        return File.ReadAllText(Path.GetFullPath(
            Path.Combine(testProjectDir, "..", "OutlookAI.Core", "Com", "OutlookComSession.cs")));
    }
}
