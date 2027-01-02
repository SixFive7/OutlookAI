// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What <c>OutlookAI.AuditLogStress</c> is asked and does not know, it refuses. With "of" taken for "off" a test would measure
/// the other way of writing, and with a wrong number of lines it would write until somebody ends it.
/// </summary>
public sealed class StressProgramArgumentsTests
{
    [Theory]
    [InlineData("10", "of")]
    [InlineData("10", "ON")]
    [InlineData("-2", "on")]
    [InlineData("ten", "on")]
    public void AWriterWithAWrongArgument_DoesNotStart(string lines, string useLock)
    {
        // The event does not exist, so a writer that takes the arguments ends at once as well, and with another exit code.
        (int exitCode, _) = StressProgram.Run(
            StressProgram.Net11, TimeSpan.FromSeconds(60),
            "write", StressProgram.Quote(Path.Combine(Path.GetTempPath(), "OutlookAI.Tests")), "w", lines, "1", useLock, "OutlookAI.Tests.NoSuchEvent");

        Assert.Equal(2, exitCode);
    }
}
