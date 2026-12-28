using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A sweep's result as the session hands it back, made of one a test wrote with the stores' names only: every store's counters
/// carry the store's entry id and its part of the folder lists. For names no two stores share; a test of two mailboxes of one
/// name writes the ids itself.
/// </summary>
internal static class SweepResults
{
    /// <summary>The entry id <see cref="ById"/> gives a store when the test has none of its own: never its name.</summary>
    internal static string IdOf(string store) => "id of " + store;

    internal static ComSweepResult ById(this ComSweepResult sweep, Func<string, string?>? idOf = null)
    {
        return new ComSweepResult(
            sweep.Items, sweep.FoldersSwept, sweep.FoldersSkipped, sweep.SweptFolders, sweep.FoldersFailed, sweep.ItemCappedFolders,
            sweep.FolderCapReached, sweep.DepthLimitReached, sweep.TimeBudgetExceeded, sweep.FoldersAbsent,
            sweep.PerStore.Select(s => s.StoreEntryId != null ? s : new ComStoreSweepCounters(
                s.StoreDisplayName, s.FoldersSwept, s.FoldersSkipped, s.FoldersFailed, s.FoldersAbsent, s.RowsUnreadable, (idOf ?? IdOf)(s.StoreDisplayName),
                Of(sweep.SweptFolders, s), Of(sweep.ItemCappedFolders, s), Of(sweep.ItemCappedFoldersUnsorted, s))).ToList(),
            sweep.RowsUnreadable, sweep.StoresUnnamed, sweep.ItemCappedFoldersUnsorted, sweep.BodiesTruncated, sweep.BodyBudgetExhausted,
            sweep.SweepBudgetExpired, sweep.SortRefusedFolders, sweep.StoresUnopened, sweep.FoldersStoppedEarly, sweep.FoldersReadWhole);
    }

    private static List<string> Of(IReadOnlyList<string> folders, ComStoreSweepCounters store) =>
        folders.Where(f => f.StartsWith(store.StoreDisplayName + "/", StringComparison.OrdinalIgnoreCase)).ToList();
}
