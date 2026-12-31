// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup puts OutlookAI's licence and the licence notices of the packages it bundles in OutlookAI's
/// folder (Q218 (a), decided by the maintainer 2026-12-15), read out of <c>Installer.iss</c>, which no
/// test here compiles. Both files are tracked at the repository's root, where the script's sources
/// resolve, so the testbed build of the same script finds them as the release build does. That the
/// notices name every program file of another maker the payload carries is the release build's to
/// check, on the payload itself (<c>Testbed/host/Publish-AddInPayload.ps1</c>).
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
    /// The packages' own notices of other people's code are copied from the package cache when the
    /// installer is built, never kept here, because they hold other people's e-mail addresses
    /// (Q218 (a)). The list names each copy under package-notices, and the build refuses one it does not.
    /// </summary>
    [Fact]
    public void TheNoticesNameThePackagesOwnNotices_ThatTheBuildCopies()
    {
        string notices = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "THIRD-PARTY-NOTICES.txt"));

        Assert.Contains("  package-notices\\", notices, StringComparison.Ordinal);
        Assert.False(Directory.Exists(Path.Combine(RepoPaths.RepoRoot(), "package-notices")), "package-notices is in the repository; the installer's build copies those files from the package cache");
    }
}
