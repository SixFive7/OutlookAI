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
        string root = RepoPaths.RepoRoot();
        string[] files = new[] { "McpServer/OutlookAI.Core", "McpServer/OutlookAI.Core.AddIn", "McpServer/OutlookAI.ComHost", "McpServer/OutlookAI.McpServer", "Services", "TaskPane" }
            .SelectMany(folder => Directory.GetFiles(Path.Combine(root, folder), "*.cs", SearchOption.AllDirectories))
            .Concat(Directory.GetFiles(root, "*.cs"))
            .Where(file => !file.Split(Path.DirectorySeparatorChar).Any(part => part is "obj" or "bin"))
            .ToArray();
        Assert.Contains(files, file => SourceText.TypeIn(file) == "OutlookComSession");
        Assert.Contains(files, file => SourceText.TypeIn(file) == "ThisAddIn");

        Assert.DoesNotContain(files, file => File.ReadAllText(file) is string text
            && (text.Contains("0x3016", StringComparison.OrdinalIgnoreCase) || text.Contains("ConversationIndexTracking", StringComparison.Ordinal)));
    }
}
