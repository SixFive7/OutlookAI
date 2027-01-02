// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>Source files read as text, for the tests that hold what a file of this repository says.</summary>
internal static class SourceText
{
    /// <summary>What <see cref="Members"/> calls the lines that stand in no member: the head and the end of a file.</summary>
    public const string NoMember = "(no member)";

    /// <summary>
    /// The source of one type: <c>Type.cs</c> and every <c>Type.*.cs</c> of its folder, one after the other, with
    /// plain line feeds. <paramref name="type"/> is the path of the first of them from the repository's root, with
    /// forward slashes and without its ending: <c>TaskPane/AITaskPane</c>. A type that is not there fails the test,
    /// because a check for something that must be absent would pass on nothing.
    /// </summary>
    public static string OfType(string type)
    {
        string main = Path.GetFullPath(Path.Combine(RepoPaths.RepoRoot(), type));
        string[] files = Directory.GetFiles(Path.GetDirectoryName(main)!, "*.cs")
            .Where(f => TypeIn(f) == Path.GetFileName(main))
            .OrderBy(f => f != main + ".cs").ThenBy(f => f, StringComparer.Ordinal).ToArray();
        Assert.True(files.Length > 0, "there is no source of " + type + " - this test has stopped proving anything");
        return string.Join("\n", files.Select(f => File.ReadAllText(f).ReplaceLineEndings("\n")));
    }

    /// <summary>The type a source file belongs to: its name up to the first dot.</summary>
    public static string TypeIn(string file)
    {
        return Path.GetFileName(file).Split('.')[0];
    }

    /// <summary>
    /// A live test's source, by type as <see cref="OfType"/> reads it. A bare name is under <c>T2/</c>; a name with
    /// a folder (<c>T3/...</c>) is relative to the test project.
    /// </summary>
    public static string LiveSource(string type)
    {
        return OfType("McpServer/OutlookAI.McpServer.Tests/" + (type.Contains('/', StringComparison.Ordinal) ? type : "T2/" + type));
    }

    /// <summary>How often <paramref name="what"/> stands in a text.</summary>
    public static int Count(string text, string what)
    {
        return text.Split(what).Length - 1;
    }

    /// <summary>A source text's lines, without carriage returns.</summary>
    public static string[] Lines(string text)
    {
        return text.Split('\n').Select(l => l.TrimEnd('\r')).ToArray();
    }

    /// <summary>
    /// The body of the member whose declaration line starts with <paramref name="declarationStart"/>: the lines between its
    /// braces, which stand alone on their lines at <paramref name="braceIndent"/>. That is four spaces for a member of a type
    /// in a file-scoped namespace and eight in a block-scoped one. <paramref name="where"/> names the file in a failure.
    /// </summary>
    public static string MemberBody(string[] lines, string declarationStart, string braceIndent, string where)
    {
        int declaration = Array.FindIndex(lines, l => l.TrimStart().StartsWith(declarationStart, StringComparison.Ordinal) && !l.EndsWith(';'));
        Assert.True(declaration >= 0, declarationStart + " was not found in " + where + " - this test has stopped proving anything");
        return string.Join("\n", BodyAfter(lines, declaration, braceIndent, where, declarationStart));
    }

    /// <summary>A member's lines without the whole-line comments, so that a sentence about a call is not taken for the call.</summary>
    public static string CodeOnly(string body)
    {
        return string.Join("\n", body.Split('\n').Where(line => !line.TrimStart().StartsWith("//", StringComparison.Ordinal)));
    }

    /// <summary>
    /// The body of the member declared on line <paramref name="declaration"/>: the lines between its braces at
    /// <paramref name="braceIndent"/>, or for a member written with an arrow what stands behind the arrow, up to its semicolon.
    /// Fails for a member that ends before either, because the next body is another member's.
    /// </summary>
    public static string[] BodyAfter(string[] lines, int declaration, string braceIndent, string where, string what)
    {
        string openBrace = braceIndent + "{";
        string closeBrace = braceIndent + "}";
        int open = Array.FindIndex(lines, declaration, l => l == openBrace || EndsAStatement(l));
        Assert.True(open >= 0, "could not find the body of " + what + " in " + where);
        int arrow = ArrowOfTheMember(CodeOnly(string.Join("\n", lines[declaration..(open + 1)])));
        if (arrow >= 0)
        {
            int end = open;
            while (end < lines.Length && !(EndsAStatement(lines[end]) && IsTheLast(end)))
            {
                end++;
            }

            Assert.True(end < lines.Length, "could not find the end of " + what + " in " + where);
            return Lines(CodeOnly(string.Join("\n", lines[declaration..(end + 1)]))[(arrow + 2)..].TrimStart());
        }

        Assert.True(lines[open] == openBrace, what + " in " + where + " has no body: the next one belongs to another member");
        int close = Array.IndexOf(lines, closeBrace, open + 1);
        Assert.True(open > declaration && close > open, "could not find the body of " + what + " in " + where);
        return lines[(open + 1)..close];

        static bool EndsAStatement(string line) => CodeOnly(line).TrimEnd().EndsWith(';');

        // A statement in a lambda's braces is followed by a line that stands deeper, or by the brace that closes them.
        bool IsTheLast(int line) => lines.Skip(line + 1).FirstOrDefault(l => l.Trim().Length > 0) is not { } next
            || !(next.StartsWith(braceIndent + " ", StringComparison.Ordinal) || next.StartsWith(closeBrace, StringComparison.Ordinal));
    }

    /// <summary>Where the arrow stands that the member is written with, or -1. One between parentheses is a lambda's.</summary>
    private static int ArrowOfTheMember(string code)
    {
        int arrow = code.IndexOf("=>", StringComparison.Ordinal);
        while (arrow >= 0 && code[..arrow].Count(c => c == '(') != code[..arrow].Count(c => c == ')'))
        {
            arrow = code.IndexOf("=>", arrow + 2, StringComparison.Ordinal);
        }

        return arrow;
    }

    /// <summary>
    /// The source of a type or of a file cut into its members, in order, and every line in exactly one of them: a
    /// member runs from its declaration to the next one, or to the brace that closes its type. What stands in none
    /// is called <see cref="NoMember"/>. Overloads are members of one name.
    /// </summary>
    public static IReadOnlyList<(string Name, string Text)> Members(string source)
    {
        List<(string Name, List<string> Lines)> members = new() { (NoMember, new List<string>()) };
        int indent = BlockScopedNamespace.IsMatch(source) ? 8 : 4;
        string endOfType = new string(' ', indent - 4) + "}";
        foreach (string line in Lines(source))
        {
            if (DeclaredName(line, indent) is string name)
            {
                members.Add((name, new List<string>()));
            }
            else if (line == endOfType)
            {
                members.Add((NoMember, new List<string>()));
            }

            members[^1].Lines.Add(line);
        }

        return members.Select(m => (m.Name, string.Join("\n", m.Lines))).ToArray();
    }

    /// <summary>The source of one member of a type of the repository, from its declaration to the next one's.</summary>
    public static string MemberOf(string type, string member) => Member(OfType(type), member, type);

    /// <summary>The first member called <paramref name="name"/>, as <see cref="Members"/> cuts it. <paramref name="where"/> names the type in a failure.</summary>
    public static string Member(string source, string name, string where)
    {
        string? text = Members(source).Where(m => m.Name == name).Select(m => m.Text).FirstOrDefault();
        Assert.True(text != null, name + " was not found in " + where + " - this test has stopped proving anything");
        return text!;
    }

    private static readonly Regex BlockScopedNamespace = new(@"^namespace [\w.]+\s*$", RegexOptions.Multiline | RegexOptions.CultureInvariant);

    /// <summary>A tuple where a type stands, whose own parentheses are not those of the member.</summary>
    private static readonly Regex TupleType = new(@"(?<=^\s*|[\w,] |<)\((?:[^()]|\([^()]*\))*\)", RegexOptions.CultureInvariant);

    private static readonly Regex NameBeforeParenthesis = new(@"^\s*[^(=;]*?\b(?<name>\w+)\s*(?:<[^>]*>)?\s*\(", RegexOptions.CultureInvariant);

    /// <summary>
    /// The member a line declares, or null. Only a line indented by exactly <paramref name="indent"/> spaces can, so a
    /// statement inside a member is never taken for one.
    /// </summary>
    private static string? DeclaredName(string line, int indent)
    {
        if (line.Length <= indent || line.TrimStart().Length != line.Length - indent || "/[{}#".Contains(line[indent], StringComparison.Ordinal))
        {
            return null;
        }

        Match name = NameBeforeParenthesis.Match(TupleType.Replace(line, "tuple"));
        return name.Success ? name.Groups["name"].Value : null;
    }
}
