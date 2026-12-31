// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where the mail server's private .NET runtime lives and when it is complete (Q172) - the one copy
/// of the answer, which setup's helper checks its work with and the add-in asks before it registers
/// the server. The machine-wide probe reads this machine's real .NET, so it is not pinned here; the
/// build machine has an SDK of the same major, which it finds (<see cref="TheBuildMachinesOwnNetCountsAsMachineWide"/>).
/// </summary>
public sealed class ServerDotnetRuntimeTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OutlookAI-ServerRuntimeTests-" + Guid.NewGuid().ToString("N"), "dotnet");

    public void Dispose() => ScratchFiles.TryDeleteTree(Path.GetDirectoryName(_root)!);

    private void Place(string relative)
    {
        string path = Path.Combine(_root, relative);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "x");
    }

    [Fact]
    public void TheRuntimeIsElevenInOutlookAIsOwnFolder()
    {
        Assert.Equal("11.0.1", ServerDotnetRuntime.Version);
        Assert.Equal("11", ServerDotnetRuntime.Major);
        Assert.Equal("dotnet", ServerDotnetRuntime.FolderName);
        // Its tail only: a test that looks %LOCALAPPDATA% up itself names the real profile folder,
        // which AuditLogIsolationTests' ratchet keeps out of test code.
        string root = ServerDotnetRuntime.DefaultRoot();
        Assert.True(Path.IsPathRooted(root), root);
        Assert.EndsWith(Path.DirectorySeparatorChar + Path.Combine("OutlookAI", "dotnet"), root, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AFolderWithTheHostResolverAndTheFrameworkIsTheWholeRuntime()
    {
        Place(Path.Combine("host", "fxr", ServerDotnetRuntime.Version, "hostfxr.dll"));
        Place(Path.Combine("shared", "Microsoft.NETCore.App", ServerDotnetRuntime.Version, "System.Private.CoreLib.dll"));

        Assert.True(ServerDotnetRuntime.IsInstalled(_root));
    }

    [Fact]
    public void AFolderWithoutTheFrameworkIsNot()
    {
        Place(Path.Combine("host", "fxr", ServerDotnetRuntime.Version, "hostfxr.dll"));

        Assert.False(ServerDotnetRuntime.IsInstalled(_root));
    }

    [Fact]
    public void AFolderWithoutTheHostResolverIsNot()
    {
        Place(Path.Combine("shared", "Microsoft.NETCore.App", ServerDotnetRuntime.Version, "System.Private.CoreLib.dll"));

        Assert.False(ServerDotnetRuntime.IsInstalled(_root));
    }

    [Fact]
    public void AnotherVersionIsNot()
    {
        Place(Path.Combine("host", "fxr", "10.0.15", "hostfxr.dll"));
        Place(Path.Combine("shared", "Microsoft.NETCore.App", "10.0.15", "System.Private.CoreLib.dll"));

        Assert.False(ServerDotnetRuntime.IsInstalled(_root));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("C:\\no\\such\\folder")]
    [InlineData("\0")]
    public void NoFolderIsNot(string? root)
    {
        Assert.False(ServerDotnetRuntime.IsInstalled(root));
        Assert.Empty(ServerDotnetRuntime.VersionsIn(root));
    }

    /// <summary>
    /// After a move of the pinned version whose download failed: the server still starts on the older copy, so it is no
    /// server without a runtime, and the pinned one is still to be fetched.
    /// </summary>
    [Fact]
    public void AnOlderElevenIsARuntimeToStartOn_AndNotTheOneToInstall()
    {
        foreach (string version in new[] { "11.0.0", "10.0.15", "12.0.0" })
        {
            Place(Path.Combine("host", "fxr", version, "hostfxr.dll"));
            Place(Path.Combine("shared", "Microsoft.NETCore.App", version, "System.Private.CoreLib.dll"));
        }

        Place(Path.Combine("host", "fxr", "11.0.7", "hostfxr.dll"));

        Assert.Equal(new[] { "11.0.0" }, ServerDotnetRuntime.VersionsIn(_root));
        Assert.False(ServerDotnetRuntime.IsInstalled(_root));
        Assert.True(ServerDotnetRuntime.IsAvailable(_root));
    }

    /// <summary>An Outlook start asks for the pinned one, and whether a server can start is asked of any: the two were one question.</summary>
    [Fact]
    public void AnOutlookStartFetchesThePinnedOne_WhateverElseIsThere()
    {
        string reconciler = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.Core", "AddIn", "McpClientReconciler.cs"));

        Assert.Matches(@"SetUpMissingRuntime\(pass, [^,]+, ServerDotnetRuntime\.IsInstalled,", reconciler);
        Assert.Contains("ServerDotnetRuntime.IsAvailable", reconciler, StringComparison.Ordinal);
    }

    [Fact]
    public void TheBuildMachinesOwnNetCountsAsMachineWide()
    {
        // The suite runs on the .NET of the major it targets, and that one is machine-wide wherever
        // the suite runs: the build VM's SDK, a developer's. So the probe must find it.
        Assert.Equal(ServerDotnetRuntime.Major, Environment.Version.Major.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Assert.True(ServerDotnetRuntime.IsMachineWideInstalled());
        Assert.True(ServerDotnetRuntime.IsAvailable());
    }
}
