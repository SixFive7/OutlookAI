// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A pattern that takes capitals and small letters for the same goes by the PC's language unless it says otherwise. In Turkish
/// the capital of <c>i</c> is not <c>I</c>, so <c>&lt;DIV&gt;</c> was no <c>div</c> there and the lines of a mail ran together.
/// </summary>
public sealed class PatternsOfAnyLanguageTests
{
    private static readonly Regex Options = new(@"(RegexOptions\.\w+\s*\|\s*)*RegexOptions\.IgnoreCase(\s*\|\s*RegexOptions\.\w+)*");

    [Fact]
    public void EveryPatternThatTakesCapitalsToo_SaysThatNoLanguageDecides()
    {
        string root = RepoPaths.RepoRoot();
        List<(string File, string Options)> found = Directory.EnumerateFiles(root, "*.cs")
            .Concat(new[] { "Services", "TaskPane", "McpServer/OutlookAI.ComHost", "McpServer/OutlookAI.Core", "McpServer/OutlookAI.Core.AddIn", "McpServer/OutlookAI.McpServer", "McpServer/OutlookAI.RuntimeSetup" }
                .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(root, folder), "*.cs", SearchOption.AllDirectories)))
            .SelectMany(file => Options.Matches(File.ReadAllText(file)).Select(match => (Path.GetFileName(file), match.Value)))
            .ToList();

        Assert.True(found.Count > 20, "only " + found.Count + " patterns were found - this test has stopped proving anything");
        Assert.DoesNotContain(found, pattern => !pattern.Options.Contains("CultureInvariant", StringComparison.Ordinal));
    }
}
