// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The read-only folder probes the live tests of a folder's search share: a store's whole folder tree, a row count for
/// one index query, and a delegate mailbox's index root. <see cref="LiveFolderScopeTests"/> and
/// <see cref="LiveDelegateFolderScopeTests"/> both ask through here, so they probe the same thing in one way.
/// </summary>
internal static class LiveFolderProbe
{
    /// <summary>Flattened folder tree of one store (list_folders, all pages).</summary>
    public static IReadOnlyList<FolderView> FolderTree(MailService service, string store)
    {
        ArgumentNullException.ThrowIfNull(service);
        List<FolderView> all = new();
        int offset = 0;
        while (true)
        {
            FoldersOutcome page = service.ListFolders(LiveIds.StoreId(service, store), offset);
            foreach (StoreFoldersView view in page.Stores)
            {
                all.AddRange(view.Folders);
            }

            if (!page.Truncated || page.NextOffset is not int next || next <= offset)
            {
                return all;
            }

            offset = next;
        }
    }

    /// <summary>How many rows one index query returns.</summary>
    public static int DrainCount(IndexSearchService index, IndexQuery query)
    {
        ArgumentNullException.ThrowIfNull(index);
        return index.Search(query).Hits.Count;
    }

    /// <summary>
    /// The delegate mailbox's index root (<c>&lt;host&gt;/1/&lt;delegate&gt;</c>), found by asking under every store: a
    /// delegate mailbox stands below the account that opens it, not under its own name.
    /// </summary>
    public static string ResolveDelegateRootScope(IndexSearchService index, string delegateStore)
    {
        ArgumentNullException.ThrowIfNull(index);
        foreach (StoreScopeInfo host in index.DiscoverStoreScopes(2000))
        {
            string candidate = host.StorePrefix + "/1/" + delegateStore;
            if (index.ScopeHasAnyItem(candidate))
            {
                return candidate;
            }
        }

        throw new InvalidOperationException($"no index root found for delegate store '{delegateStore}'");
    }
}
