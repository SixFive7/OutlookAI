// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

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

    /// <summary>
    /// The list gives each file's licence in its last column. A licence whose text belongs in this file has words of it here,
    /// with the copyright lines it names, and a new licence has to be added before a package under it can ship.
    /// </summary>
    [Fact]
    public void TheNoticesReproduceEachLicenceTheirListNames()
    {
        var textsOf = new Dictionary<string, string[]>(StringComparer.Ordinal)
        {
            ["MIT"] = ["Permission is hereby granted, free of charge, to any person obtaining a copy", "Copyright (c) .NET Foundation and Contributors", "Copyright (c) .NET Foundation. All rights reserved."],
            ["Apache-2.0"] = ["TERMS AND CONDITIONS FOR USE, REPRODUCTION, AND DISTRIBUTION", "Copyright (c) 2024-2026 Model Context Protocol a Series of LF Projects, LLC."],

            // These say in words where their terms are.
            ["Microsoft's, from Visual Studio"] = ["The files from Visual Studio are Microsoft's"],
            ["RegisterAI License: FSL 1.1, MIT after five years"] = ["RegisterAI.exe license, in OutlookAI's folder under RegisterAI, to read it."],
        };
        string notices = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "THIRD-PARTY-NOTICES.txt"));
        string[] named = SourceText.Lines(notices)
            .Where(line => Regex.IsMatch(line, @"^  \S.*\.(dll|exe|deploy)  "))
            .Select(line => Regex.Split(line.Trim(), "  +")[^1]).Distinct().ToArray();

        Assert.Contains("MIT", named);
        foreach (string licence in named)
        {
            Assert.True(textsOf.ContainsKey(licence), "the notices name the licence '" + licence + "', and this test knows no text of it");
            Assert.All(textsOf[licence], text => Assert.Contains(text, notices, StringComparison.Ordinal));
        }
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
