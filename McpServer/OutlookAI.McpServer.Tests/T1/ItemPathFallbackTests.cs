// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Store, folders and item name from <c>System.ItemPathDisplay</c>, <c>/store/folder/.../item</c>, for a hit whose address
/// does not lead to its mail. The paths are made up.
/// </summary>
public sealed class ItemPathFallbackTests
{
    [Fact]
    public void TryDerive_NestedPath_SplitsStoreFoldersAndItem()
    {
        Assert.True(ItemPathFallback.TryDerive("/alice@example.com/Inbox/Projects/Q3 report", out ItemPathFallback? fallback));

        Assert.Equal("alice@example.com", fallback!.StoreDisplayName);
        Assert.Equal(new[] { "Inbox", "Projects" }, fallback.FolderPath);
        Assert.Equal("Q3 report", fallback.ItemDisplayName);
    }

    [Fact]
    public void TryDerive_ItemDirectlyUnderStore_HasEmptyFolderPath()
    {
        Assert.True(ItemPathFallback.TryDerive("/alice@example.com/root item", out ItemPathFallback? fallback));

        Assert.Empty(fallback!.FolderPath);
        Assert.Equal("root item", fallback.ItemDisplayName);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("no-leading-slash/Inbox/x")]
    [InlineData("/only-store")]
    [InlineData("//starts-empty/x")]
    public void TryDerive_RejectsMalformedPaths(string? path)
    {
        Assert.False(ItemPathFallback.TryDerive(path, out ItemPathFallback? fallback));
        Assert.Null(fallback);
    }
}
