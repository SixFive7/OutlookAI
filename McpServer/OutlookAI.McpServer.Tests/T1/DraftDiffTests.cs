// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the pane writes of an answer: only what differs from the draft (<see cref="DraftDiff"/>).</summary>
public sealed class DraftDiffTests
{
    private static string[] Words(string text) => text.Length == 0 ? Array.Empty<string>() : text.Split(' ');

    [Theory]
    [InlineData("a b c", "a b c", "")]
    [InlineData("a b c", "a x c", "1+1>1+1")]
    [InlineData("a b c", "a c", "1+1>1+0")]
    [InlineData("a c", "a b c", "1+0>1+1")]
    [InlineData("a b c d e", "x b c y e z", "0+1>0+1 3+1>3+1 5+0>5+1")]
    [InlineData("a b", "c d e", "0+2>0+3")]
    [InlineData("", "a b", "0+0>0+2")]
    [InlineData("a b", "", "0+2>0+0")]
    [InlineData("a a a b", "a b", "1+2>1+0")]
    public void TheChanges_AreTheSmallestThere(string old, string now, string expected)
    {
        IReadOnlyList<DraftDiff.Change> changes = DraftDiff.Between(Words(old), Words(now));

        Assert.Equal(expected, string.Join(" ", changes.Select(c => $"{c.Old}+{c.OldCount}>{c.New}+{c.NewCount}")));
        Assert.Equal(Words(now), Applied(Words(old), Words(now), changes));
    }

    /// <summary>A line that stayed counts for more than any number of empty ones that did.</summary>
    [Theory]
    [InlineData("Beta||Gamma", "|Beta|Gamma", "0+1>0+0 2+0>1+1", "0+0>0+1 1+1>2+0")]
    [InlineData("one||||", "||||one", "0+1>0+0 5+0>4+1", "0+0>0+4 1+4>5+0")]
    [InlineData("a|b|c", "a|x|c", "1+1>1+1", "1+1>1+1")]
    public void WhatWeighsMore_StaysTheSameFirst(string old, string now, string even, string weighed)
    {
        string[] before = old.Split('|');
        string Changes(Func<int, int>? weight)
        {
            IReadOnlyList<DraftDiff.Change> changes = DraftDiff.Between(before, now.Split('|'), weight);
            Assert.Equal(now.Split('|'), Applied(before, now.Split('|'), changes));
            return string.Join(" ", changes.Select(c => $"{c.Old}+{c.OldCount}>{c.New}+{c.NewCount}"));
        }

        Assert.Equal(even, Changes(weight: null));
        Assert.Equal(weighed, Changes(i => before[i].Length > 0 ? 100 : 1));
    }

    [Fact]
    public void TextsTooLongToCompare_AreOneChangeBetweenTheirEqualEnds()
    {
        string[] old = Enumerable.Range(0, 3000).Select(i => i is 0 or 2999 ? "same" : "old" + i).ToArray();
        string[] now = Enumerable.Range(0, 3000).Select(i => i is 0 or 2999 ? "same" : i == 1500 ? "old1500" : "new" + i).ToArray();

        DraftDiff.Change change = Assert.Single(DraftDiff.Between(old, now));

        Assert.Equal((1, 2998, 1, 2998), (change.Old, change.OldCount, change.New, change.NewCount));
    }

    /// <summary>Written back to front, as the pane does.</summary>
    private static List<string> Applied(string[] old, string[] now, IReadOnlyList<DraftDiff.Change> changes)
    {
        List<string> text = old.ToList();
        foreach (DraftDiff.Change change in changes.Reverse())
        {
            text.RemoveRange(change.Old, change.OldCount);
            text.InsertRange(change.Old, now.Skip(change.New).Take(change.NewCount));
        }

        return text;
    }
}
