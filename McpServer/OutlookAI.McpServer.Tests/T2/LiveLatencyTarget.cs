// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One indexed store and how many items it holds, as its own folders report them.</summary>
/// <param name="Store">The store's display name, exactly as the indexed list names it.</param>
/// <param name="Items">Total items across the store's folders (PR_CONTENT_COUNT), or null when they could not be
/// counted.</param>
/// <param name="Complete">False when the folder walk did not read the whole tree: <paramref name="Items"/> is then only
/// a lower bound.</param>
public sealed record LiveStoreSize(string Store, long? Items, bool Complete = true);

/// <summary>
/// Which indexed store a time limit on the search index is measured against: the largest one.
/// <para>
/// The limits are meant for a large mailbox. The first indexed store on a test guest is the test mailbox with a few
/// dozen items, and there a query that is far too slow still keeps within two seconds. So these tests read content in
/// the first store, where the senders and attachments are, and measure time in the largest.
/// </para>
/// <para>
/// Largest goes by the items that the store's own folders report, read once per test process over COM. The index's
/// first 2000 rows cannot tell: they come in no order, and can all be of the store that was indexed first. Reading
/// every row of a large store is itself the slow query that these tests measure. A store that could not be counted, or
/// only in part, is refused, because a limit measured on a store that only looked largest proves nothing.
/// </para>
/// <para>
/// <c>T1/LatencyTargetTests</c> holds the choice, and that the tests that measure time take their store from here.
/// </para>
/// </summary>
public static class LiveLatencyTarget
{
    private static readonly object Gate = new();
    private static (string Key, IReadOnlyList<LiveStoreSize> Sizes, string Largest)? _measured;

    /// <summary>
    /// Every indexed store's size and the largest of them, measured once per test process for the indexed list
    /// <paramref name="settings"/> names. Read-only: one COM session of its own and one folder walk per indexed store.
    /// It is static and no fixture, because the tests that measure the index are in several collections.
    /// </summary>
    public static (IReadOnlyList<LiveStoreSize> Sizes, string Largest) Measure(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        IReadOnlyList<string> indexed = settings.RequireIndexedStores();
        string key = string.Join("\n", indexed);
        lock (Gate)
        {
            if (_measured is { } known && string.Equals(known.Key, key, StringComparison.Ordinal))
            {
                return (known.Sizes, known.Largest);
            }

            using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
            List<LiveStoreSize> sizes = indexed
                .Select(store => SizeOf(store, session.ListFolders(
                    session.GetStoreDetails().Single(d => string.Equals(d.DisplayName, store, StringComparison.OrdinalIgnoreCase)).StoreId,
                    MailService.FolderWalkAbsoluteCap)))
                .ToList();
            string largest = Largest(sizes);
            _measured = (key, sizes, largest);
            return (sizes, largest);
        }
    }

    /// <summary>
    /// A store's size from its folder walk: the sum of every folder's item count. A walk that stopped at the cap, or
    /// that met a folder that did not open, is marked incomplete, and <see cref="Largest"/> refuses it. A store of
    /// which the walk returned no folder has no size at all.
    /// </summary>
    public static LiveStoreSize SizeOf(string store, ComFolderTree tree)
    {
        ArgumentNullException.ThrowIfNull(tree);
        List<ComFolderInfo> folders = tree.Folders
            .Where(f => string.Equals(f.StoreDisplayName, store, StringComparison.OrdinalIgnoreCase))
            .ToList();
        long? items = folders.Count == 0 ? null : folders.Sum(f => f.ItemCount ?? 0);
        return new LiveStoreSize(store, items, !tree.WalkCapReached && tree.NotRead.Count == 0);
    }

    /// <summary>
    /// The store with the most items. Of two equal ones it is the one that the indexed list names first, so that the
    /// choice is the same in every run.
    /// </summary>
    /// <param name="sizes">Every indexed store, in the indexed list's order.</param>
    public static string Largest(IReadOnlyList<LiveStoreSize> sizes)
    {
        ArgumentNullException.ThrowIfNull(sizes);
        if (sizes.Count == 0)
        {
            throw new InvalidOperationException(
                "There is no indexed store to time a latency bound on. The index tier's latency tests measure "
                + "the largest indexed store, and this machine's settings name none.");
        }

        foreach (LiveStoreSize size in sizes)
        {
            if (size.Items == null || !size.Complete)
            {
                throw new InvalidOperationException(
                    $"Cannot tell which indexed store is largest: '{size.Store}' "
                    + (size.Items == null ? "could not be counted" : "was only partly counted - its folder walk stopped short")
                    + ". A latency bound timed on a store that merely LOOKED largest proves less than it says, so this "
                    + "refuses instead of guessing. Every indexed store's folders must report their item counts.");
            }
        }

        LiveStoreSize largest = sizes[0];
        foreach (LiveStoreSize size in sizes)
        {
            if (size.Items!.Value > largest.Items!.Value)
            {
                largest = size;
            }
        }

        return largest.Store;
    }

    /// <summary>The first hit that came from the store to measure, <paramref name="largest"/>.</summary>
    public static HitSummary FirstOf(IReadOnlyList<HitSummary> hits, string largest)
    {
        ArgumentNullException.ThrowIfNull(hits);
        return hits.FirstOrDefault(hit => string.Equals(hit.Store, largest, StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException($"none of the {hits.Count} hits came from the largest indexed store '{largest}'");
    }

    /// <summary>The line that says in a test's output which store was measured, and why.</summary>
    public static string Describe(IReadOnlyList<LiveStoreSize> sizes, string chosen)
    {
        ArgumentNullException.ThrowIfNull(sizes);
        return "latency target: '" + chosen + "', the largest indexed store ("
            + string.Join(", ", sizes.Select(s => s.Store + "=" + (s.Items?.ToString("N0", CultureInfo.InvariantCulture) ?? "?")))
            + " items)";
    }
}
