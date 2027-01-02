// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The lists that the later pages of an answer are cut from: which are kept, how long, and when a page is from another one.</summary>
public sealed class KeptForPagesTests
{
    private readonly KeptForPages<string, string> _lists;
    private DateTime _now = new(2026, 1, 2, 12, 0, 0, DateTimeKind.Utc);
    private int _read;

    public KeptForPagesTests() => _lists = new KeptForPages<string, string>(() => _now);

    /// <summary>The list for a page, and whether it is said to be another one than that of the page before.</summary>
    private (string List, bool Anew) Page(string asked, int offset)
    {
        string list = _lists.For(asked, offset, () => asked + " " + ++_read, out bool anew);
        return (list, anew);
    }

    [Fact]
    public void AList_IsKeptFiveMinutesAfterItsLastPage_AndNotAfterItsFirst()
    {
        Assert.Equal(("a 1", false), Page("a", 0));
        for (int page = 1; page <= 4; page++)
        {
            _now = _now.AddMinutes(4);
            Assert.Equal(("a 1", false), Page("a", page));
        }

        _now = _now.AddMinutes(5).AddSeconds(1);
        Assert.Equal(("a 2", true), Page("a", 5));
        Assert.Equal(("a 2", false), Page("a", 6));
    }

    [Fact]
    public void FourListsAreKept_AndPastTheseTheOneUsedLongestAgoGoes()
    {
        foreach (string asked in new[] { "a", "b", "c", "d" })
        {
            Assert.False(Page(asked, 0).Anew);
        }

        Assert.Equal(("a 1", false), Page("a", 1));
        _ = Page("e", 0);
        Assert.Equal(("a 1", false), Page("a", 2));
        Assert.Equal(("c 3", false), Page("c", 1));
        Assert.Equal(("b 6", true), Page("b", 1));
    }

    [Fact]
    public void AFirstPage_IsAlwaysReadAnew_AndForgettingOneListKeepsTheOthers()
    {
        _ = Page("a", 0);
        _ = Page("b", 0);
        Assert.Equal(("a 3", false), Page("a", 0));
        _lists.Forget("a");
        Assert.Equal(("b 2", false), Page("b", 1));
        Assert.Equal(("a 4", true), Page("a", 1));
        _lists.Forget();
        Assert.Equal(("b 5", true), Page("b", 1));
    }

    /// <summary>A change that comes while a list is read can be missing in it, so that one serves its own page only.</summary>
    [Fact]
    public void AListDuringWhichSomethingChanged_IsNotKept()
    {
        _ = _lists.For("a", 0, () =>
        {
            _lists.Forget();
            return "old";
        }, out _);
        Assert.Equal(("a 1", true), Page("a", 1));
    }
}
