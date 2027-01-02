// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where the mail server's own .NET runtime is, and when it is complete. Setup's helper checks its work with this, and the
/// add-in asks it before it registers the server. The .NET of the whole PC is that of the machine the suite runs on
/// (<see cref="TheBuildMachinesOwnNetCountsAsMachineWide"/>).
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
        // Its tail only: a test that looks %LOCALAPPDATA% up itself names the real profile folder, which
        // AuditLogIsolationTests keeps out of test code.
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
    /// The pinned version moved up and its download failed: the server still starts on the older copy, and the pinned one is
    /// still to be fetched.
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

    /// <summary>
    /// .NET starts nothing when a file of it is missing, and looks nowhere else while the folder is there. So no AI app is given a server
    /// that cannot start, and the person reads what helps.
    /// </summary>
    [Fact]
    public void ACopyThatLostAFileIsNoRuntimeToStartOn_AlsoWhereThePcHasItsOwn()
    {
        Assert.True(ServerDotnetRuntime.IsAvailable(_root));
        Place(Path.Combine("host", "fxr", ServerDotnetRuntime.Version, "hostfxr.dll"));
        Place(Path.Combine("shared", "Microsoft.NETCore.App", ServerDotnetRuntime.Version, "System.Private.CoreLib.dll"));
        File.WriteAllText(Path.Combine(_root, ServerDotnetRuntime.CountFile), "2");
        Assert.True(ServerDotnetRuntime.IsAvailable(_root));

        File.WriteAllText(Path.Combine(_root, ServerDotnetRuntime.CountFile), "3");

        Assert.False(ServerDotnetRuntime.IsAvailable(_root));
        Assert.Contains("has lost a file", ServerDotnetRuntime.MissingText(null, lostAFile: true), StringComparison.Ordinal);
        Assert.DoesNotContain("at every Outlook start", ServerDotnetRuntime.MissingText(null, lostAFile: true), StringComparison.Ordinal);
        Directory.Delete(_root, recursive: true);
        Directory.CreateDirectory(_root);
        Assert.False(ServerDotnetRuntime.IsAvailable(_root));
    }

    /// <summary>The server asks for 11.0.0, and .NET gives it no preview of that. A developer's PC can have one.</summary>
    [Fact]
    public void APreviewOfElevenIsNone()
    {
        Place(Path.Combine("host", "fxr", "11.0.0-rc.2.25502.107", "hostfxr.dll"));
        Place(Path.Combine("shared", "Microsoft.NETCore.App", "11.0.0-rc.2.25502.107", "System.Private.CoreLib.dll"));

        Assert.Empty(ServerDotnetRuntime.VersionsIn(_root));
    }

    /// <summary>
    /// An Outlook start fetches the pinned version unless that very one is there; whether the server can start is asked of any.
    /// Asked as one question, an older copy would keep the pinned version away for good.
    /// </summary>
    [Fact]
    public void AnOutlookStartFetchesThePinnedOne_WhateverElseIsThere()
    {
        string reconciler = SourceText.OfType("McpServer/OutlookAI.Core.AddIn/McpClientReconciler");

        Assert.Matches(@"SetUpMissingRuntime\(pass, [^,]+, ServerDotnetRuntime\.IsInstalled,", reconciler);
        Assert.Contains("ServerDotnetRuntime.IsAvailable", reconciler, StringComparison.Ordinal);
    }

    [Fact]
    public void TheBuildMachinesOwnNetCountsAsMachineWide()
    {
        // The suite runs on a .NET of the major it targets, and that one is machine-wide wherever the suite runs: the build VM's
        // SDK, a developer's. So the probe has to find it.
        Assert.Equal(ServerDotnetRuntime.Major, Environment.Version.Major.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Assert.True(ServerDotnetRuntime.IsMachineWideInstalled());
        Assert.True(ServerDotnetRuntime.IsAvailable());
    }
}
