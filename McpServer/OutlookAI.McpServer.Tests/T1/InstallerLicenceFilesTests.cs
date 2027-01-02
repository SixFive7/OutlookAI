// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup puts OutlookAI's licence and the notices of the packages it bundles in OutlookAI's folder, read out of
/// <c>Installer.iss</c>. Both files stand at the root of the repository, where the script looks for them. That the notices
/// name every program file of another maker is checked by the build, on the files themselves
/// (<c>Testbed/host/Publish-AddInPayload.ps1</c>).
/// </summary>
public sealed class InstallerLicenceFilesTests
{
    [Fact]
    public void SetupInstallsTheLicenceAsLicenceTxt_AndTheThirdPartyNotices_IntoOutlookAIsFolder()
    {
        string[] files = InstallerScript.Section(InstallerScript.Text(), "Files");

        Assert.Contains("Source: \"LICENSE\"; DestDir: \"{app}\"; DestName: \"LICENSE.txt\"; Flags: ignoreversion", files);
        Assert.Contains("Source: \"THIRD-PARTY-NOTICES.txt\"; DestDir: \"{app}\"; Flags: ignoreversion", files);
        Assert.True(File.Exists(Path.Combine(RepoPaths.RepoRoot(), "LICENSE")), "LICENSE is not at the repository's root");
        Assert.True(File.Exists(Path.Combine(RepoPaths.RepoRoot(), "THIRD-PARTY-NOTICES.txt")), "THIRD-PARTY-NOTICES.txt is not at the repository's root");
    }

    [Fact]
    public void TheNoticesReproduceEachLicenceTheirListNames()
    {
        string notices = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "THIRD-PARTY-NOTICES.txt"));

        Assert.Contains("  McpServer\\ModelContextProtocol.dll ", notices, StringComparison.Ordinal);
        Assert.Contains("TERMS AND CONDITIONS FOR USE, REPRODUCTION, AND DISTRIBUTION", notices, StringComparison.Ordinal);
        Assert.Contains("Copyright (c) 2024-2026 Model Context Protocol a Series of LF Projects, LLC.", notices, StringComparison.Ordinal);
        Assert.Contains("Copyright (c) .NET Foundation and Contributors", notices, StringComparison.Ordinal);
        Assert.Contains("Permission is hereby granted, free of charge, to any person obtaining a copy", notices, StringComparison.Ordinal);
    }

    /// <summary>
    /// The packages' own notices hold other people's e-mail addresses, so they are copied from the package cache when the
    /// installer is built and never kept here. The list names each copy under package-notices, and the build refuses one it does
    /// not name.
    /// </summary>
    [Fact]
    public void TheNoticesNameThePackagesOwnNotices_ThatTheBuildCopies()
    {
        string notices = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "THIRD-PARTY-NOTICES.txt"));

        Assert.Contains("  package-notices\\", notices, StringComparison.Ordinal);
        Assert.False(Directory.Exists(Path.Combine(RepoPaths.RepoRoot(), "package-notices")), "package-notices is in the repository; the installer's build copies those files from the package cache");
    }
}
