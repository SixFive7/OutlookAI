// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Where this test project and the repository around it are on disk, for a test that reads a file of the repository. The build
/// writes the test project's directory into the assembly (<c>AssemblyMetadata("TestProjectDir")</c> in the csproj), so it is
/// the checkout that was built.
/// </summary>
internal static class RepoPaths
{
    /// <summary>The test project's directory, as it was when the assembly was built.</summary>
    public static string TestProjectDir()
    {
        return typeof(RepoPaths).Assembly
                .GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => a.Key == "TestProjectDir")?.Value
            ?? throw new InvalidOperationException("AssemblyMetadata 'TestProjectDir' is missing.");
    }

    /// <summary>The repository root: <c>&lt;repo&gt;/McpServer/OutlookAI.McpServer.Tests/</c> is two levels below it.</summary>
    public static string RepoRoot()
    {
        return Path.GetFullPath(Path.Combine(TestProjectDir(), "..", ".."));
    }
}
