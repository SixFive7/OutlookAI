// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>Where one guarded collection stands in this run.</summary>
public enum GuardedCollectionPosition
{
    /// <summary>
    /// The order was not published, or this collection is not in it. It can be the last one then, so the run is checked: once too
    /// often costs time, and never would leave the run without its guard.
    /// </summary>
    Unknown = 0,

    /// <summary>Another guarded collection comes after this one, so the tripwire keeps its first count.</summary>
    NotLast = 1,

    /// <summary>No guarded collection comes after this one, so the run is checked here.</summary>
    Last = 2,
}

/// <summary>
/// Which collections this run holds, published by <see cref="SuiteCollectionOrderer"/> before any fixture is built. xunit hands
/// the orderer the collections that are left after the filter, so it alone knows which one comes last. Every guarded fixture asks
/// here, as it ends, whether another guarded one follows.
/// <para>
/// Without this, <see cref="LiveStoreCountTripwire"/> would compare its counts only in a run that holds one fixed last collection.
/// A run with a filter, which is how the live tests are mostly run, would count every mailbox, compare nothing and pass.
/// </para>
/// </summary>
public static class LiveTierRunPlan
{
    private static readonly object Gate = new();
    private static IReadOnlyList<string>? _ordered;

    /// <summary>Records the collections of this run, in the order in which they run. Doing it twice does no harm.</summary>
    public static void Publish(IEnumerable<string> orderedCollectionNames)
    {
        ArgumentNullException.ThrowIfNull(orderedCollectionNames);
        List<string> ordered = orderedCollectionNames.Where(name => name != null).ToList();
        lock (Gate)
        {
            _ordered = ordered;
        }
    }

    /// <summary>The published order, or null when nothing has been published.</summary>
    public static IReadOnlyList<string>? Current
    {
        get
        {
            lock (Gate)
            {
                return _ordered;
            }
        }
    }

    /// <summary>
    /// Whether a run holds <paramref name="collectionName"/> and nothing else. Tests that take the machine over ask this before
    /// they do, so that no other collection meets what they leave. Without a published order the answer is no.
    /// </summary>
    public static bool SelectsOnly(IReadOnlyList<string>? ordered, string collectionName)
    {
        return ordered is { Count: > 0 } && ordered.All(c => string.Equals(c, collectionName, StringComparison.Ordinal));
    }

    /// <summary>Where <paramref name="collectionName"/> sits in the run being executed.</summary>
    public static GuardedCollectionPosition PositionOf(string collectionName)
    {
        return PositionIn(Current, collectionName);
    }

    /// <summary>
    /// The rule behind <see cref="PositionOf"/>, with the order handed in so that T1 can test it. The run is checked at the last
    /// guarded collection of the order. For a collection that is not in the order the answer is
    /// <see cref="GuardedCollectionPosition.Unknown"/>.
    /// </summary>
    public static GuardedCollectionPosition PositionIn(IReadOnlyList<string>? ordered, string collectionName)
    {
        ArgumentNullException.ThrowIfNull(collectionName);
        if (ordered == null || ordered.Count == 0)
        {
            return GuardedCollectionPosition.Unknown;
        }

        int index = -1;
        for (int i = 0; i < ordered.Count; i++)
        {
            if (string.Equals(ordered[i], collectionName, StringComparison.Ordinal))
            {
                index = i;
                break;
            }
        }

        if (index < 0)
        {
            return GuardedCollectionPosition.Unknown;
        }

        for (int i = index + 1; i < ordered.Count; i++)
        {
            if (LiveCollections.IsGuarded(ordered[i]))
            {
                return GuardedCollectionPosition.NotLast;
            }
        }

        return GuardedCollectionPosition.Last;
    }

    /// <summary>For tests: forgets the order.</summary>
    internal static void ResetForTests()
    {
        lock (Gate)
        {
            _ordered = null;
        }
    }
}
