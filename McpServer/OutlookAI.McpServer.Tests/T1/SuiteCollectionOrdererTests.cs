// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The collection orderer has two jobs. It sets the order: the collection that closes Outlook last, and the stdio shape tests
/// just before it. And it publishes which collections this run has (<see cref="LiveTierRunPlan"/>). Only the orderer sees what
/// the command line's filter left, and the count tripwire has to know after which collection the run ends.
/// </summary>
public sealed class SuiteCollectionOrdererTests
{
    /// <summary>An <see cref="ITestCollection"/> with a display name, which is all the orderer reads.</summary>
    private sealed class Collection : LongLivedMarshalByRefObject, ITestCollection
    {
        public ITypeInfo? CollectionDefinition => null;

        // Settable, and with a public parameterless constructor on the class: xunit's analyzers want both of an ITestCollection.
        public string DisplayName { get; set; } = string.Empty;

        public ITestAssembly TestAssembly => null!;

        public Guid UniqueID { get; } = Guid.NewGuid();

        public void Deserialize(IXunitSerializationInfo info)
        {
        }

        public void Serialize(IXunitSerializationInfo info)
        {
        }
    }

    private static List<string> Order(params string[] displayNames)
    {
        return new SuiteCollectionOrderer()
            .OrderTestCollections(displayNames.Select(n => (ITestCollection)new Collection { DisplayName = n }))
            .Select(c => c.DisplayName)
            .ToList();
    }

    [Fact]
    public void ALiveRunTakesItsCollectionsInTheOrderOfTheirList_TheWireTestsLate_AndTheOneThatEndsOutlookLast()
    {
        try
        {
            Assert.Equal(LiveCollections.All, Order(LiveCollections.All.Reverse().ToArray()));
            Assert.Equal(new[] { LiveCollections.McpToolShape, LiveCollections.Lifecycle }, LiveCollections.All.TakeLast(2));
        }
        finally
        {
            LiveTierRunPlan.ResetForTests();
        }
    }

    [Fact]
    public void OrderingPublishesTheRunPlan_SoAFilteredRunKnowsWhereItEnds()
    {
        try
        {
            LiveTierRunPlan.ResetForTests();
            Order(LiveCollections.ShowInOutlook);

            // Without the plan the position is Unknown, and the tripwire compares at the end of every collection. With it, it compares
            // once, after the one collection the filter left.
            Assert.Equal(GuardedCollectionPosition.Last, LiveTierRunPlan.PositionOf(LiveCollections.ShowInOutlook));
            Assert.Equal(new[] { LiveCollections.ShowInOutlook }, LiveTierRunPlan.Current);
        }
        finally
        {
            LiveTierRunPlan.ResetForTests();
        }
    }

    [Fact]
    public void NonLiveCollections_ComeFirst_ByName()
    {
        try
        {
            List<string> ordered = Order("Zebra", LiveCollections.Contacts, "Alpha");

            Assert.Equal(new[] { "Alpha", "Zebra", LiveCollections.Contacts }, ordered);
        }
        finally
        {
            LiveTierRunPlan.ResetForTests();
        }
    }
}
