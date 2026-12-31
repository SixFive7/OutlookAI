// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the live tests of a mailbox's table take for a number that is behind Outlook's, and what for a mail that went through the Outbox in between.</summary>
public sealed class FolderTableComparisonTests
{
    [Theory]
    [InlineData("Outbox", 1, true, false)]
    [InlineData("Outbox", 1, false, true)]
    [InlineData("Outbox", -1, true, true)]
    [InlineData("Inbox", 1, true, true)]
    [InlineData("Inbox", -1, true, true)]
    public void OnlyMoreInTheOutboxWhileMailIsSent_IsNoDifference(string folder, int more, bool mailIsSent, bool differs)
    {
        ComFolderCounts outlook = Counts(null, 0);

        Assert.Empty(FolderTableComparison.Differences(outlook, Counts(null, 0), outlook, mayBeNamed: true, mailIsSent));
        Assert.Equal(differs, FolderTableComparison.Differences(outlook, Counts(folder, more), outlook, mayBeNamed: true, mailIsSent).Count == 1);
    }

    [Fact]
    public void AnOutboxUnderAnotherName_IsADifference_AlsoWhileMailIsSent()
    {
        ComFolderCounts outlook = Counts(null, 0);

        Assert.Single(FolderTableComparison.Differences(outlook, Counts("Outbox", 1, "Sent Items"), outlook, mayBeNamed: true, mailIsSent: true));
    }

    /// <summary>Two folders with five items each, one of them with as many <paramref name="more"/>, or under another name.</summary>
    private static ComFolderCounts Counts(string? changed, int more, string? name = null)
    {
        ComFolderCount One(string folder) => new(
            folder == changed ? name ?? folder : folder, folder == changed ? name ?? folder : folder, "id of " + folder, 5 + (folder == changed ? more : 0), isOutbox: folder == "Outbox");
        return new ComFolderCounts(new[] { One("Inbox"), One("Outbox") }, allRead: true);
    }
}
