// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the checks that read source rest on: a type is read whole over however many files it has, a type that is
/// not there fails, and a member is cut out of it to its own end.
/// </summary>
public sealed class SourceTextTests
{
    private const string Session = "McpServer/OutlookAI.Core/Com/OutlookComSession";

    [Fact]
    public void AType_IsReadOverAllItsFiles_TheMainOneFirst()
    {
        string folder = Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.Core", "Com");
        string[] files = Directory.GetFiles(folder, "OutlookComSession*.cs");
        Assert.True(files.Length > 1, "OutlookComSession has one file, so this proves nothing");

        string source = SourceText.OfType(Session);

        Assert.Equal(files.Sum(f => SourceText.Lines(File.ReadAllText(f)).Length), SourceText.Lines(source).Length);
        Assert.StartsWith(File.ReadAllText(Path.Combine(folder, "OutlookComSession.cs")).ReplaceLineEndings("\n"), source, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("McpServer/OutlookAI.Core/Com/OutlookComSessio")]
    [InlineData("McpServer/OutlookAI.Core/Com/OutlookComSession.cs")]
    public void ATypeThatIsNotThere_Fails(string type)
    {
        Assert.ThrowsAny<XunitException>(() => SourceText.OfType(type));
    }

    [Fact]
    public void AMember_EndsAtTheNextOne_AndAtTheEndOfItsType()
    {
        const string source = """
            namespace A.B
            {
                public sealed partial class C
                {
                    private readonly object _gate = new object();

                    public C(int x)
                    {
                        if (x > 0)
                            Run(x);
                    }

                    /// <summary>Two values.</summary>
                    private static (int First, string? Second)? Pair<T>(List<(int, T)> from)
                    {
                        return null;
                    }

                    partial void Later();
                }
            }

            namespace A.B
            {
                public sealed partial class C
                {
                    private const int Top = 3;

                    void IDisposable.Dispose() => Run(0);
                }
            }
            """;

        IReadOnlyList<(string Name, string Text)> members = SourceText.Members(source);

        Assert.Equal(
            new[] { SourceText.NoMember, "C", "Pair", "Later", SourceText.NoMember, "Dispose", SourceText.NoMember },
            members.Select(m => m.Name));
        Assert.Equal(SourceText.Lines(source), members.SelectMany(m => SourceText.Lines(m.Text)));
        Assert.Equal("        partial void Later();", SourceText.Member(source, "Later", "C"));
        Assert.Contains("private const int Top", members[4].Text, StringComparison.Ordinal);
        Assert.ThrowsAny<XunitException>(() => SourceText.Member(source, "Gone", "C"));
    }

    [Theory]
    [InlineData("private (bool SignatureInjected, long TextBefore) ComposeReopened(", "ComposeReopened")]
    [InlineData("private static List<(string Name, (int From, int To) Place)> PlacesIn(string text)", "PlacesIn")]
    [InlineData("public ComDraftCreateResult? TryCreateNewDraft(", "TryCreateNewDraft")]
    [InlineData("internal static T Bounded<T>(string what, Func<T> work)", "Bounded")]
    [InlineData("private object? _namespace;", SourceText.NoMember)]
    [InlineData("private readonly Dictionary<string, (int From, int To)> _places = new Dictionary<string, (int, int)>();", SourceText.NoMember)]
    [InlineData("    inspector = draft.GetInspector(0);", SourceText.NoMember)]
    [InlineData("[InlineData(1)]", SourceText.NoMember)]
    public void AMembersName_IsReadOffItsDeclaration(string line, string name)
    {
        Assert.Equal(name, SourceText.Members("    " + line)[^1].Name);
    }

    /// <summary>The designer's file announces a partial method that another file of the type holds.</summary>
    [Fact]
    public void AMembersBody_IsNotLookedForWhereItIsOnlyAnnounced()
    {
        string[] lines = { "    partial void End();", "    void Other()", "    {", "        Wrong();", "    }", "    partial void End()", "    {", "        Right();", "    }" };

        Assert.Equal("        Right();", SourceText.MemberBody(lines, "partial void End(", "    ", "C"));
    }

    /// <summary>A member written with an arrow has no braces of its own, and the next pair is another member's.</summary>
    [Theory]
    [InlineData("    int Wanted()|        => Right();", "Right();")]
    [InlineData("    int Wanted() => Right(a => a + 1);", "Right(a => a + 1);")]
    [InlineData("    int Wanted() => Right(() =>|    {|        One();||        Two();|    });", "Right(() =>|    {|        One();||        Two();|    });")]
    [InlineData("    int Wanted(int a) => a switch|    {|        1 => 2,|        _ => 3,|    };", "a switch|    {|        1 => 2,|        _ => 3,|    };")]
    [InlineData("    Wanted() : base(a => a)|    {|        Right();|    }", "        Right();")]
    public void AMembersBody_IsItsOwn_WithBracesOrWithAnArrow(string member, string body)
    {
        string[] lines = (member + "||    /// <summary>Another; one.</summary>|    void Other()|    {|        Wrong();|    }|}").Split('|');

        Assert.Equal(body, string.Join("|", SourceText.BodyAfter(lines, 0, "    ", "C", "Wanted")));
        Assert.Equal("        Wrong();", SourceText.MemberBody(lines, "void Other(", "    ", "C"));
    }

    [Fact]
    public void AMemberThatIsOnlyAnnounced_HasNoBody()
    {
        string[] lines = { "    partial void Wanted();", "", "    int Other() => Wrong();" };

        Assert.ThrowsAny<XunitException>(() => SourceText.BodyAfter(lines, 0, "    ", "C", "Wanted"));
    }
}
