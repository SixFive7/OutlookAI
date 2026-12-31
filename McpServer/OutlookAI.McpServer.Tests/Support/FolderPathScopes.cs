// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests;

/// <summary>A search's scope for a folder a test names by its path, <c>Inbox/Offers</c>: the product takes the names one by one.</summary>
internal static class FolderPathScopes
{
    internal static FolderScopeResolution OfPrimary(string storePrefix, string? folder, bool includeSubfolders) =>
        FolderScopeResolver.ForPrimaryStoreSegments(storePrefix, folder?.Split('/'), includeSubfolders);

    internal static FolderScopeResolution OfDelegate(
        string delegateStoreScope, string? folder, bool includeSubfolders, IReadOnlyList<string>? comFolderPaths, bool comFolderPathsTruncated = false) =>
        FolderScopeResolver.ForDelegateStoreSegments(
            delegateStoreScope, folder?.Split('/'), includeSubfolders,
            comFolderPaths?.Select(p => (IReadOnlyList<string>)p.Split('/')).ToList(), comFolderPathsTruncated);
}
