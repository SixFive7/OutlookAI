// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Finds an indexed store's index scope for the live tests, in three steps: a sample of 2000 mail rows in no order; for a
/// store named by an address that the sample missed, the mail addressed to it; and then the index's own listing of store
/// roots (<see cref="IndexSearchService.ListStoreRoots"/>).
/// <para>
/// The third step is needed: a sample can hold no row at all of a store of 160,000 items beside a smaller one, and such a
/// store has no address to ask by.
/// </para>
/// <para>
/// Two rules keep the listing from answering wrongly. A name that it holds more than once is never guessed between: two
/// profiles can each have a store of that name, and the other one's scope would measure the wrong store. And a root with
/// nothing indexed below it does not count: after a reset of the index or a store's new name the root can be back while
/// nothing below it is, and a test would measure an empty store.
/// </para>
/// </summary>
internal static class LiveIndexScopes
{
    /// <summary>The sample size every live discovery uses.</summary>
    public const int SampleSize = 2000;

    /// <summary>
    /// The scope of <paramref name="storeDisplayName"/>, or null when none of the three steps finds one.
    /// <paramref name="sample"/> is a sample already taken, so that a caller with several stores takes one; null takes a
    /// new one.
    /// </summary>
    public static StoreScopeInfo? Find(
        IndexSearchService index,
        string storeDisplayName,
        IReadOnlyList<StoreScopeInfo>? sample = null,
        string? userRoot = null)
    {
        ArgumentNullException.ThrowIfNull(index);
        ArgumentException.ThrowIfNullOrWhiteSpace(storeDisplayName);

        sample ??= index.DiscoverStoreScopes(SampleSize);
        StoreScopeInfo? found = sample.FirstOrDefault(s =>
            string.Equals(s.StoreDisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase));
        if (found != null)
        {
            return found;
        }

        if (storeDisplayName.IndexOf('@', StringComparison.Ordinal) >= 0)
        {
            found = index.TryDiscoverStoreScopeByAddress(storeDisplayName);
            if (found != null)
            {
                return found;
            }
        }

        StoreScopeInfo? root = FindRoot(
            index.ListStoreRoots(userRoot ?? IndexSearchService.CurrentUserMapiRoot()), storeDisplayName);
        return root != null && index.ScopeHasAnyItem(root.StorePrefix) ? root : null;
    }

    /// <summary>The scope of <paramref name="storeDisplayName"/>; the test fails when the index shows none.</summary>
    public static StoreScopeInfo Require(IndexSearchService index, string storeDisplayName)
    {
        StoreScopeInfo? scope = Find(index, storeDisplayName);
        Assert.True(scope != null, $"store scope of '{storeDisplayName}' not discoverable in the index");
        return scope!;
    }

    /// <summary>
    /// The one root of that name in <paramref name="roots"/>, or null when there is none, or more than one, which is never
    /// guessed between.
    /// </summary>
    public static StoreScopeInfo? FindRoot(IReadOnlyList<StoreScopeInfo> roots, string storeDisplayName)
    {
        ArgumentNullException.ThrowIfNull(roots);
        List<StoreScopeInfo> named = roots
            .Where(r => string.Equals(r.StoreDisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase))
            .ToList();
        return named.Count == 1 ? named[0] : null;
    }
}
