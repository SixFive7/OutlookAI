// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every source file of the repository names OutlookAI's licence in one line, so that a file copied out
/// of the repository does not lose it: an SPDX line, as a comment, above everything else in the file. No
/// line names the copyright holder, because that name stands in <c>LICENSE</c> alone (Q186 (a)).
/// <para>
/// <b>When this fails on a file you made:</b> put the line it names at the top of the file, with an empty
/// line below it. In a script that empty line has a job: PowerShell takes comments that touch as one, and a
/// help block that touches another comment is not read as help.
/// </para>
/// </summary>
public sealed class SourceLicenceLineTests
{
    private const string Licence = "SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr";

    /// <summary>The kinds of source file, each with what opens a comment line in it.</summary>
    private static readonly Dictionary<string, string> CommentOf = new(StringComparer.OrdinalIgnoreCase)
    {
        [".cs"] = "//",
        [".ps1"] = "#",
        [".iss"] = ";",
        [".vbs"] = "'",
    };

    /// <summary>Folders with nothing tracked in them: what a build writes, Git's own, and other checkouts.</summary>
    private static readonly HashSet<string> NotSource = new(StringComparer.OrdinalIgnoreCase)
    {
        ".git", ".vs", ".work", "bin", "obj", "node_modules", "packages", "worktrees", "TestResults",
    };

    [Fact]
    public void EverySourceFile_NamesTheLicenceInItsFirstLine()
    {
        string root = RepoPaths.RepoRoot();
        List<string> files = SourceFiles(root).ToList();

        // A walk that finds nothing would pass every check below.
        foreach (string kind in CommentOf.Keys)
        {
            Assert.Contains(files, f => Path.GetExtension(f).Equals(kind, StringComparison.OrdinalIgnoreCase));
        }

        string[] without = files
            .Where(f => !CarriesTheLine(f, File.ReadAllText(f)))
            .Select(f => Path.GetRelativePath(root, f).Replace('\\', '/'))
            .Order(StringComparer.Ordinal)
            .ToArray();

        Assert.True(without.Length == 0,
            $"{without.Length} of {files.Count} source files do not open with the licence line, a comment that reads " +
            $"\"{Licence}\", and an empty line below it:{Environment.NewLine}{string.Join(Environment.NewLine, without)}");
    }

    [Theory]
    [InlineData("A.cs", "// " + Licence + "\n\nusing System;\n", true)]
    [InlineData("A.cs", "// " + Licence + "\r\n\r\nusing System;\r\n", true)]
    [InlineData("A.ps1", "# " + Licence + "\n\n<#\n", true)]
    [InlineData("A.iss", "; " + Licence + "\n\n", true)]
    [InlineData("A.vbs", "' " + Licence + "\n\n", true)]
    [InlineData("A.cs", "using System;\n// " + Licence + "\n\n", false)]
    [InlineData("A.cs", "// " + Licence + "\nusing System;\n", false)]
    [InlineData("A.cs", "// SPDX-License-Identifier: MIT\n\nusing System;\n", false)]
    [InlineData("A.ps1", "// " + Licence + "\n\n<#\n", false)]
    [InlineData("A.ps1", "", false)]
    public void TheLineCounts_OnlyAsACommentOnTheFirstLineWithAnEmptyLineBelow(string name, string text, bool carries)
    {
        Assert.Equal(carries, CarriesTheLine(name, text));
    }

    private static bool CarriesTheLine(string path, string text)
    {
        string[] lines = text.Split('\n', 3);

        return lines.Length == 3
            && lines[0].TrimEnd('\r') == CommentOf[Path.GetExtension(path)] + " " + Licence
            && lines[1].TrimEnd('\r').Length == 0;
    }

    private static IEnumerable<string> SourceFiles(string folder)
    {
        foreach (string file in Directory.EnumerateFiles(folder))
        {
            if (CommentOf.ContainsKey(Path.GetExtension(file)))
            {
                yield return file;
            }
        }

        foreach (string below in Directory.EnumerateDirectories(folder).Where(d => !NotSource.Contains(Path.GetFileName(d))))
        {
            foreach (string file in SourceFiles(below))
            {
                yield return file;
            }
        }
    }
}
