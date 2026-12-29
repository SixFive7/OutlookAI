using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The rows of the server's folder table as folders (question 260): what a row does not have is not known, and never 0.</summary>
public sealed class ServerMailboxTests
{
    [Fact]
    public void ARow_BecomesAFolder_WithItsPathAndItsKey()
    {
        byte[] inbox = { 1 };
        byte[] projects = { 2 };
        List<ComServerFolder> folders = ServerMailbox.FoldersIn(new[]
        {
            // The one below stands first: the table's order says nothing.
            Row(projects, parent: inbox, key: 0xAB, "2025", 7, "IPF.Note", hidden: null),
            Row(inbox, parent: new byte[] { 9 }, key: 0xCD, "Inbox", 40, "IPF.Note", hidden: false),
        });

        Assert.Equal(new[] { "Inbox/2025", "Inbox" }, folders.Select(f => f.Path));
        Assert.Equal(new[] { Key(0xAB), Key(0xCD) }, folders.Select(f => f.Key));
        Assert.Equal(new long?[] { 7, 40 }, folders.Select(f => f.Items));
        Assert.All(folders, f => Assert.True(f.IsMailFolder && !f.IsHidden));
    }

    [Fact]
    public void WhatTheServerDoesNotSay_IsNotKnown()
    {
        ComServerFolder folder = Assert.Single(ServerMailbox.FoldersIn(new[] { new object?[7] }));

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
    public void WhichFoldersAreForMail_IsAsOnThisPc(string containerClass, bool forMail)
    {
        Assert.Equal(forMail, ServerMailbox.FoldersIn(new[] { Row(new byte[] { 1 }, null, 1, "A", 1, containerClass, hidden: true) }).Single().IsMailFolder);
    }

    [Fact]
    public void AParentThatIsItsOwn_EndsThePath()
    {
        byte[] self = { 1 };
        ComServerFolder folder = Assert.Single(ServerMailbox.FoldersIn(new[] { Row(self, self, 1, "Loop", 1, null, null) }));

        Assert.StartsWith("Loop/Loop/", folder.Path, StringComparison.Ordinal);
        Assert.True(folder.Path.Length < 400);
    }

    private static string Key(byte value) => string.Concat(Enumerable.Repeat(value.ToString("X2", System.Globalization.CultureInfo.InvariantCulture), 22));

    private static object?[] Row(byte[] id, byte[]? parent, byte key, string name, int items, string? containerClass, bool? hidden)
        => new object?[] { id, parent, Enumerable.Repeat(key, 22).ToArray(), name, items, containerClass, hidden };
}
