// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A program that a test started and that does not end: the test says so in time, and the program goes.</summary>
public sealed class ProgramsTests
{
    private static readonly TimeSpan Ample = TimeSpan.FromMinutes(1);

    [Fact]
    public void AProgramThatDoesNotEnd_FailsTheTestInTime_AndIsStopped()
    {
        using Process program = Programs.Start("cmd.exe", "/d", "/c", "echo begun& ping -n 600 127.0.0.1 >nul");
        Assert.Equal("begun", Programs.NextLine(program, Ample));

        Assert.ThrowsAny<XunitException>(() => Programs.ToTheEnd(program, TimeSpan.FromMilliseconds(100)));

        Assert.True(program.HasExited, "it still runs");
    }

    [Fact]
    public void OfAProgramThatEnds_EverythingItSaidIsRead()
    {
        using Process program = Programs.Start("cmd.exe", "/d", "/c", "echo one& echo two>&2& exit 3");

        Assert.Equal((3, "one\r\n", "two\r\n"), Programs.ToTheEnd(program, Ample));
    }
}
