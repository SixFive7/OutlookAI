// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A live test that changed a setting of the person puts it back before it does anything else to clean up. A step before it that
/// fails would leave the setting changed for good, and a draft that stays is found again by the sweep.
/// </summary>
public sealed class LiveSettingsRestoredFirstTests
{
    [Fact]
    public void EveryCleanUpThatPutsASettingBack_BeginsWithIt()
    {
        List<string> late = new();
        int found = 0;
        foreach (string file in new[] { "T2", "T3" }.SelectMany(folder => Directory.EnumerateFiles(Path.Combine(RepoPaths.TestProjectDir(), folder), "*.cs")))
        {
            string[] lines = SourceText.Lines(File.ReadAllText(file));
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i].Trim() != "finally")
                {
                    continue;
                }

                string[] steps = SourceText.BodyAfter(lines, i, lines[i][..^"finally".Length], file, "finally")
                    .Select(line => line.Trim()).Where(line => line.Length > 0 && !line.StartsWith("//", StringComparison.Ordinal) && line is not ("try" or "{")).ToArray();
                if (!steps.Any(step => step.EndsWith(".Restore();", StringComparison.Ordinal)))
                {
                    continue;
                }

                found++;
                if (!steps[0].EndsWith(".Restore();", StringComparison.Ordinal))
                {
                    late.Add(Path.GetFileName(file) + ":" + (i + 1) + " begins with: " + steps[0]);
                }
            }
        }

        Assert.True(found >= 7, "found only " + found + " clean-ups that put a setting back - this test has stopped proving anything");
        Assert.Empty(late);
    }
}
