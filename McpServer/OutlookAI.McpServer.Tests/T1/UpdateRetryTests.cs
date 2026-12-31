// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An update whose download failed is tried again at the next check, as the README says. The updater asks GitHub whether
/// the release changed since the one it read, and with that one still remembered the answer after a failed download is
/// "not modified": the error disappeared and nothing was fetched while that Outlook ran. The add-in is built only on the
/// maintainer's workstation, so this reads its source, as <see cref="ClaudeServiceProcessTests"/> does.
/// </summary>
public sealed class UpdateRetryTests
{
    [Fact]
    public void ACheckThatFailsForgetsTheReleaseItRead_AndARefusedInstallerIsRemembered()
    {
        string check = SourceText.CodeOnly(SourceText.MemberBody(
            SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Services", "UpdateService.cs"))),
            "private static async Task CheckForUpdateAsync(", "        ", "Services/UpdateService.cs"));

        int read = check.IndexOf("_etag = newEtag;", StringComparison.Ordinal);
        int download = check.IndexOf("HttpCompletionOption.ResponseHeadersRead", StringComparison.Ordinal);
        Assert.True(read > 0 && download > read, "the release is remembered before the download");
        Assert.Matches(@"catch \(OperationCanceledException\)\s*\{\s*_etag = null;", check);
        Assert.Matches(@"catch \(Exception ex\)\s*\{\s*_etag = null;", check);

        // Nowhere else: the same file would be refused again, at 48 MB every ten minutes.
        Assert.Equal(2, Regex.Matches(check, @"_etag = null;").Count);
    }
}
