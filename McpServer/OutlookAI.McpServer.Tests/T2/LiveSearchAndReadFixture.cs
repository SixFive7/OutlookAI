// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the live tests that search and read: one MailService for the whole collection, so that an id a
/// search gave out is still good for the read after it. It may start Outlook and never stops it.
/// </summary>
public sealed class LiveSearchAndReadFixture : IDisposable
{
    public LiveSearchAndReadFixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the teardown, so that a failing teardown cannot skip the tripwire. Whether the run is verified
            // here depends on the filter, which LiveTierRunPlan knows.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.SearchAndRead);
        }
    }

    private void DisposeCore()
    {
        // Lets go of the COM references only: Outlook keeps running.
        Service.Dispose();
    }
}

[CollectionDefinition(LiveCollections.SearchAndRead)]
public sealed class LiveSearchAndReadCollection : ICollectionFixture<LiveSearchAndReadFixture>
{
}
