// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every walk over Outlook's store list goes through <c>StoreWalker</c>, so that a store Outlook cannot open is passed over in
/// one place. No test machine has such a store, so this reads the source of every <c>.cs</c> file but the walker's own.
/// <para>
/// Outlook's <c>Stores</c> may not be indexed, counted or enumerated where it is read from a namespace. A variable that holds it
/// may only be handed to the walker (<c>StoreWalker</c>, <c>HoldStoreEntries</c>), to the one find by name
/// (<c>OutlookAutomation.FindStore</c> and what calls it) or to the corpus tool's code that hands it on, or be released.
/// </para>
/// </summary>
public sealed class StoreWalkPinTests
{
    /// <summary>A namespace's <c>Stores</c>, read the ways this repository reads it.</summary>
    private const string StoresRead = @"(?:\(\(dynamic\)\s*\w+!?\)|\b(?:ns|_namespace|nameSpace|namespaceObject)\b!?)\s*\.Stores\b";

    private static readonly Regex DirectWalk = new Regex(
        StoresRead + @"\s*(?:\[|\.Item\s*\(|\.Count\b)|foreach\s*\([^)]*\bin\s+" + StoresRead,
        RegexOptions.CultureInvariant);

    private static readonly Regex StoresAssigned = new Regex(
        @"\b(?<var>[A-Za-z_]\w*)\s*=\s*(?:\(\s*(?:object|dynamic)\s*\)\s*)?" + StoresRead + @"\s*;",
        RegexOptions.CultureInvariant);

    private static readonly Regex Text = new Regex(@"'(?:[^'\\]|\\.)'|""(?:[^""\\]|\\.)*""", RegexOptions.CultureInvariant);

    [Fact]
    public void NoCodeWalksOutlooksStoreList_ButTheStoreWalker()
    {
        List<string> violations = new List<string>();
        HashSet<string> reading = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string file in SourceFiles())
        {
            string relative = Path.GetRelativePath(RepoPaths.RepoRoot(), file).Replace('\\', '/');
            if (SourceText.TypeIn(file) is "StoreWalker" or nameof(StoreWalkPinTests))
            {
                continue;
            }

            string[] lines = File.ReadAllLines(file);
            HashSet<string> tracked = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < lines.Length; i++)
            {
                string code = CodeOf(lines[i]);
                if (DirectWalk.IsMatch(code))
                {
                    violations.Add(relative + ":" + (i + 1) + " walks the store list where it reads it: " + lines[i].Trim());
                }

                foreach (Match assigned in StoresAssigned.Matches(code))
                {
                    tracked.Add(assigned.Groups["var"].Value);
                }
            }

            if (tracked.Count == 0)
            {
                continue;
            }

            reading.Add(SourceText.TypeIn(file));
            foreach (string variable in tracked)
            {
                Regex use = new Regex(@"\b" + Regex.Escape(variable) + @"\b", RegexOptions.CultureInvariant);
                for (int i = 0; i < lines.Length; i++)
                {
                    string code = CodeOf(lines[i]);
                    if (!use.IsMatch(code))
                    {
                        continue;
                    }

                    if (use.IsMatch(WithoutAllowedUses(code, variable)))
                    {
                        violations.Add(relative + ":" + (i + 1) + " uses '" + variable + "', a store list it read, other than by handing it to the walker: " + lines[i].Trim());
                    }
                }
            }
        }

        Assert.True(violations.Count == 0, string.Join("\n", violations));

        // That the scan still finds what it guards: the four types that read the store list into a variable.
        foreach (string expected in new[] { "OutlookComSession", "LiveOutlookTestMailer", "LiveComposeDrafts", "ComCorpusMailbox" })
        {
            Assert.True(reading.Contains(expected), expected + " reads no store list any more - this test has stopped proving anything about it.");
        }
    }

    [Theory]
    [InlineData("int count = ns.Stores.Count;")]
    [InlineData("dynamic store = ((dynamic)ns).Stores[i];")]
    [InlineData("object s = _namespace!.Stores.Item(i);")]
    [InlineData("foreach (dynamic s in ns.Stores)")]
    public void AHandWrittenWalkWhereTheListIsRead_IsCaught(string line)
    {
        Assert.Matches(DirectWalk, line);
    }

    [Theory]
    [InlineData("store = stores[i];")]
    [InlineData("int count = stores.Count;")]
    [InlineData("store = stores.Item(i);")]
    public void AHandWrittenWalkOverAVariable_IsCaught(string line)
    {
        Assert.Matches(new Regex(@"\bstores\b"), WithoutAllowedUses(line, "stores"));
    }

    [Theory]
    [InlineData("foreach (StoreSlot slot in StoreWalker.Walk(stores))")]
    [InlineData("foreach (StoreSlot slot in StoreWalker.Walk((object)stores))")]
    [InlineData("return StoreWalker.Count(stores);")]
    [InlineData("object? there = StoreWalker.Open(stores, position.Value);")]
    [InlineData("using HeldStores held = HoldStoreEntries(stores);")]
    [InlineData("store = FindStore(stores, storeDisplayName);")]
    [InlineData("return OutlookAutomation.FindStore((object)stores, storeDisplayName);")]
    [InlineData("Release(stores);")]
    [InlineData("Q149Com.Release(stores);")]
    [InlineData("dynamic? stores = null;")]
    [InlineData("stores = ns.Stores;")]
    public void HandingTheListToTheWalker_IsAllowed(string line)
    {
        Assert.DoesNotMatch(new Regex(@"\bstores\b"), WithoutAllowedUses(line, "stores"));
    }

    [Theory]
    [InlineData("throw new InvalidOperationException(\"Two stores are called so.\"); // stores", false)]
    [InlineData("Write(\"a\" + stores.Count + \"b\");", true)]
    [InlineData("Write($\"{stores.Count} of them\");", true)]
    public void AWordInATextOrAComment_IsNoUseOfTheList(string line, bool isUse)
    {
        Assert.Equal(isUse, Regex.IsMatch(CodeOf(line), @"\bstores\b"));
    }

    /// <summary>The line with every allowed use of <paramref name="variable"/> taken out.</summary>
    private static string WithoutAllowedUses(string code, string variable)
    {
        string v = Regex.Escape(variable);
        string[] allowed =
        {
            @"\b(?:object|dynamic)\??\s+" + v + @"\s*=\s*null\s*;",
            @"\b(?:object|dynamic)?\??\s*" + v + @"\s*=\s*(?:\(\s*(?:object|dynamic)\s*\)\s*)?" + StoresRead + @"\s*;",
            @"\bRelease\(\s*" + v + @"\s*\)",
            @"\bStoreWalker\.(?:Walk|Count)\(\s*(?:\(object\)\s*)?" + v + @"!?\s*\)",
            @"\bStoreWalker\.Open\(\s*" + v + @"\s*,",
            @"\bHoldStoreEntries\(\s*(?:object\s+)?" + v + @"\s*(?:\)|,)",
            @"\bFindStore\(\s*(?:\(object\)\s*|object\s+|dynamic\s+)?" + v + @"!?\s*,",
            @"\bwork\(\s*ns!?,\s*" + v + @"!?,\s*checkpoint\s*\)",
            @"\(\s*ns,\s*" + v + @",\s*checkpoint\s*\)\s*=>",
        };

        string rest = code;
        foreach (string pattern in allowed)
        {
            rest = Regex.Replace(rest, pattern, string.Empty, RegexOptions.CultureInvariant);
        }

        return rest;
    }

    /// <summary>
    /// A line without its comment, which is the whole line or its rest after <c>//</c>, and without the words of its texts. A text with
    /// a brace in it stays, because it can be an interpolated one, which holds code.
    /// </summary>
    private static string CodeOf(string line)
    {
        line = Text.Replace(line, text => text.Value.Contains('{', StringComparison.Ordinal) ? text.Value : "\"\"");
        string trimmed = line.TrimStart();
        if (trimmed.StartsWith("//", StringComparison.Ordinal) || trimmed.StartsWith("*", StringComparison.Ordinal))
        {
            return string.Empty;
        }

        int comment = line.IndexOf(" // ", StringComparison.Ordinal);
        return comment < 0 ? line : line.Substring(0, comment);
    }

    private static IEnumerable<string> SourceFiles()
    {
        string root = RepoPaths.RepoRoot();
        return Directory.EnumerateFiles(root, "*.cs", SearchOption.AllDirectories)
            .Where(f =>
            {
                string relative = Path.GetRelativePath(root, f).Replace('\\', '/');
                return !relative.Split('/').Any(segment => segment.StartsWith(".", StringComparison.Ordinal)
                    || segment.Equals("bin", StringComparison.OrdinalIgnoreCase)
                    || segment.Equals("obj", StringComparison.OrdinalIgnoreCase));
            });
    }
}
