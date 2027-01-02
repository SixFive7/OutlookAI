// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The release at shutdown makes nothing.
/// <para>
/// <c>ServerRuntime</c> holds its gateway in a <c>Lazy</c>, so a plain <c>Gateway.Dispose()</c> on the way out would make one in a
/// server that never needed Outlook, only to throw it away. One <c>IsValueCreated</c> check keeps that from happening.
/// </para>
/// <para>
/// All of it is one test method: <c>ServerRuntime</c> is static state of the process and releases once, so a second method
/// would test the second call in whichever order xunit runs them. For the first assertion to hold, no other test of this
/// assembly may use <c>ServerRuntime.Service</c> or <c>ServerRuntime.Gateway</c>.
/// </para>
/// <para>
/// That the shipped <c>Program</c> calls this is held by <c>T3/ComHostSupervisionCiTests</c>.
/// </para>
/// </summary>
public sealed class ServerShutdownReleaseTests
{
    [Fact]
    public void ReleasingOnShutdown_NeverBuildsAGatewayThatNothingAskedFor()
    {
        Assert.False(
            ServerRuntime.HasGateway,
            "no test in this assembly uses ServerRuntime, so nothing should have built a gateway before this ran");

        ServerRuntime.ReleaseOutlookResources();

        Assert.False(
            ServerRuntime.HasGateway,
            "shutdown forced the Lazy and built a COM gateway the server never needed");

        // A second call does nothing.
        ServerRuntime.ReleaseOutlookResources();
        Assert.False(ServerRuntime.HasGateway);
    }
}
