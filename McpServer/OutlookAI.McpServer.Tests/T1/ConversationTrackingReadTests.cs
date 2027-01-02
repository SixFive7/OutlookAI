// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The product never reads <c>PR_CONVERSATION_INDEX_TRACKING</c> (0x3016). Reading it from a draft through the item's
/// PropertyAccessor made Outlook crash (Office LTSC 2024, 16.0.17932), with access violations in ntdll.dll and
/// OLMAPI32.DLL.
/// <para>
/// This test reads the sources, because the crash needs a real Outlook.
/// </para>
/// </summary>
public sealed class ConversationTrackingReadTests
{
    [Fact]
    public void NoProductSource_ReadsConversationIndexTracking()
    {
        List<string> offenders = new List<string>();
        int scanned = 0;
        foreach (string file in new[] { "OutlookAI.Core", "OutlookAI.Core.AddIn" }
            .SelectMany(project => Directory.EnumerateFiles(Path.Combine(RepoPaths.RepoRoot(), "McpServer", project), "*.cs", SearchOption.AllDirectories)))
        {
            if (file.Contains(Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
                || file.Contains(Path.DirectorySeparatorChar + "bin" + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            scanned++;
            string text = File.ReadAllText(file);
            if (text.Contains("0x3016", StringComparison.OrdinalIgnoreCase)
                || text.Contains("ConversationIndexTracking", StringComparison.Ordinal))
            {
                offenders.Add(Path.GetFileName(file));
            }
        }

        Assert.True(scanned > 50, "only " + scanned + " Core source file(s) found - this test has stopped proving anything");
        Assert.Empty(offenders);
    }
}
