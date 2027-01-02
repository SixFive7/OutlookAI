// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Asking the index for a conversation by its ID, and for the largest mails first.</summary>
[Trait("TimeZone", "Machine")]
public sealed class WsSqlBuilderPhase2Tests
{
    private const string SyntheticScope = "mapi16://{S-1-5-21-1111111111-2222222222-3333333333-1001}/alice@example.com($deadbeef)";

    [Fact]
    public void ConversationIdEquals_EmitsEqualityPredicate()
    {
        string sql = WsSqlBuilder.Build(new IndexQuery
        {
            Scope = SyntheticScope,
            Kinds = KindFilter.MailKindOnly,
            ConversationIdEquals = "ABCDEF0123456789",
            Top = 50,
        });

        Assert.Contains("System.Message.ConversationID='ABCDEF0123456789'", sql, StringComparison.Ordinal);
        Assert.Contains($"SCOPE='{SyntheticScope}'", sql, StringComparison.Ordinal);
        Assert.EndsWith("ORDER BY System.Message.DateReceived DESC", sql, StringComparison.Ordinal);
    }

    [Fact]
    public void ConversationIdEquals_EscapesSingleQuotes()
    {
        string sql = WsSqlBuilder.Build(new IndexQuery
        {
            Kinds = KindFilter.MailKindOnly,
            ConversationIdEquals = "abc'def",
        });

        Assert.Contains("System.Message.ConversationID='abc''def'", sql, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("bad\ncontrol")]
    public void ConversationIdEquals_RejectsEmptyAndControlCharacters(string value)
    {
        var query = new IndexQuery { ConversationIdEquals = value };
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    [Fact]
    public void TheOrder_IsNewestFirst()
    {
        string sql = WsSqlBuilder.Build(new IndexQuery { Kinds = KindFilter.MailKindOnly });
        Assert.EndsWith("ORDER BY System.Message.DateReceived DESC", sql, StringComparison.Ordinal);
    }
}
