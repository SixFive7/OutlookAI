// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The guard around the live T3 tests that start the built server and talk to it over a pipe. They share no state, but
/// a live test in no collection would run against the mailboxes without the count of every store before and after, and
/// without the check that Outlook is healthy. A fixture is the only way that xunit offers to run something before the
/// first test of a group and after its last one.
/// <para>
/// It holds no <c>MailService</c> and no COM session: these tests are about a server process that they start
/// themselves, and a session held open beside it could change what they see.
/// </para>
/// </summary>
public sealed class LiveMcpToolShapeFixture : IDisposable
{
    public LiveMcpToolShapeFixture()
    {
        Settings = LiveTestSettings.Load();

        // No count of every store, no live tests. This also checks that Outlook is healthy.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
    }

    public LiveTestSettings Settings { get; }

    public void Dispose()
    {
        LiveStoreCountTripwire.CollectionFinished(LiveCollections.McpToolShape);
    }
}

[CollectionDefinition(LiveCollections.McpToolShape)]
public sealed class LiveMcpToolShapeCollection : ICollectionFixture<LiveMcpToolShapeFixture>
{
}
