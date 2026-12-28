using System;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A search term has one length limit, <c>SearchTermRules.MaxTermLength</c>, and the index statement's builder
/// holds a term to it: driven with a term at the boundary and one past it.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchTermLimitTests
{
    private static string TermOfLength(int length) => new string('a', length);

    private static string BuildIndexStatement(string term)
    {
        return WsSqlBuilder.Build(new IndexQuery { Terms = new[] { term }, Top = 10 });
    }

    /// <summary>A term exactly at the limit is accepted.</summary>
    [Fact]
    public void ATermAtTheLimit_IsAccepted()
    {
        string term = TermOfLength(SearchTermRules.MaxTermLength);

        string sql = BuildIndexStatement(term);

        Assert.Contains(term, sql, StringComparison.Ordinal);
    }

    /// <summary>A term one character past the limit is rejected, saying why.</summary>
    [Fact]
    public void ATermPastTheLimit_IsRejected()
    {
        string term = TermOfLength(SearchTermRules.MaxTermLength + 1);

        ArgumentException indexTier = Assert.Throws<ArgumentException>(() => BuildIndexStatement(term));

        Assert.Contains("too long", indexTier.Message, StringComparison.OrdinalIgnoreCase);
    }
}
