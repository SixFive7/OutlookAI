// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

[assembly: TestCollectionOrderer("OutlookAI.McpServer.Tests.SuiteCollectionOrderer", "OutlookAI.McpServer.Tests")]

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The order of the collections, which run one at a time (<c>xunit.runner.json</c>): those without a guard by name, then the
/// guarded ones in the order of <see cref="LiveCollections.All"/>. There LiveLifecycle is the last: it closes Outlook and
/// starts it again, which holds up the syncing of mail. In the middle of a run, the Sent Items copy of an earlier
/// collection's test mail would then come in after that collection had cleaned up, and a later check for leftovers would find
/// it.
/// <para>
/// xunit gives this class the collections that are left after the command line's filter, before any fixture is made. It is the
/// only place that knows which collection ends the run, so it tells <see cref="LiveTierRunPlan"/>: the count of the mails in
/// every store is compared at the end of that one. Where it does not know, it is compared at the end of every collection.
/// </para>
/// </summary>
public sealed class SuiteCollectionOrderer : ITestCollectionOrderer
{
    /// <inheritdoc />
    public IEnumerable<ITestCollection> OrderTestCollections(IEnumerable<ITestCollection> testCollections)
    {
        // A list, because the plan is published now, and a query read twice would order everything twice.
        List<ITestCollection> ordered = testCollections
            .OrderBy(c => Rank(c.DisplayName))
            .ThenBy(c => c.DisplayName, StringComparer.Ordinal)
            .ToList();

        LiveTierRunPlan.Publish(ordered.Select(c => c.DisplayName));
        return ordered;
    }

    /// <summary>The place of a guarded collection in the run; every other collection comes before the first of them.</summary>
    private static int Rank(string? displayName)
    {
        return LiveCollections.All.ToList().IndexOf(displayName ?? string.Empty);
    }
}
