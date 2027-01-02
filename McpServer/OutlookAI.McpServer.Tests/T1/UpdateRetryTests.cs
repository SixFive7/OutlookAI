// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An update whose download failed is tried again at the next check, as the README says. The updater asks GitHub
/// whether the release changed since the one it read. If it still remembered that one after a failed download, the
/// answer would be "not modified": the error would go and nothing would be fetched while this Outlook runs. The build
/// VM cannot build the add-in, so this reads its source, as <see cref="ClaudeServiceProcessTests"/> does.
/// </summary>
public sealed class UpdateRetryTests
{
    [Fact]
    public void ACheckThatFailsForgetsTheReleaseItRead_AndARefusedInstallerIsRemembered()
    {
        string check = SourceText.CodeOnly(SourceText.MemberBody(
            SourceText.Lines(SourceText.OfType("Services/UpdateService")),
            "private static async Task CheckForUpdateAsync(", "        ", "Services/UpdateService"));

        int read = check.IndexOf("_etag = newEtag;", StringComparison.Ordinal);
        int download = check.IndexOf("HttpCompletionOption.ResponseHeadersRead", StringComparison.Ordinal);
        Assert.True(read > 0 && download > read, "the release is remembered before the download");
        Assert.Matches(@"catch \(OperationCanceledException\)\s*\{\s*_etag = null;", check);
        Assert.Matches(@"catch \(Exception ex\)\s*\{\s*_etag = null;", check);

        // Nowhere else: an installer that was refused would be downloaded again every ten minutes, 48 MB each time.
        Assert.Equal(2, Regex.Matches(check, @"_etag = null;").Count);
    }
}
