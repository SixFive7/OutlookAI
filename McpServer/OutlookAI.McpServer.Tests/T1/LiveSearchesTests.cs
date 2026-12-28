using OutlookAI.Core.SearchCheck;
using OutlookAI.McpServer.Tests.T2;

using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the live tests ask search again (<see cref="LiveSearches"/>): as the refusal says, a few times, and then the test
/// fails with the refusal's words - without the subject of a mail that is not the test's own.
/// </summary>
public sealed class LiveSearchesTests
{
    private readonly List<double> _waited = new();
    private int _asked;

    [Fact]
    public void AnAnswer_IsTakenAtOnce()
    {
        Assert.Equal("the answer", Ask(refusals: 0, () => Refusal("changing", 10)));
        Assert.Equal((1, 0), (_asked, _waited.Count));
    }

    [Fact]
    public void ARefusalWithATime_IsAskedAgainAfterThatTime_AndNeverLaterThanAMinute()
    {
        Assert.Equal("the answer", Ask(refusals: 3, () => Refusal("changing", _asked == 2 ? 300 : 5)));
        Assert.Equal(new double[] { 5, LiveSearches.LongestWaitSeconds, 5 }, _waited);
    }

    [Fact]
    public void ARefusalWithoutATime_FailsAtOnce_WithItsWords()
    {
        FailException failed = Assert.Throws<FailException>(() => Ask(refusals: 1, () => Refusal("the mailbox is not in the index", null)));
        Assert.Contains("asked 1 time(s)", failed.Message, StringComparison.Ordinal);
        Assert.Contains("the mailbox is not in the index", failed.Message, StringComparison.Ordinal);
        Assert.Empty(_waited);
    }

    [Fact]
    public void ASearchThatStaysRefused_FailsWithTheLastRefusal()
    {
        FailException failed = Assert.Throws<FailException>(() => Ask(refusals: int.MaxValue, () => Refusal("refusal number " + _asked, 5)));
        Assert.Equal((LiveSearches.MostAsks, LiveSearches.MostAsks - 1), (_asked, _waited.Count));
        Assert.Contains("refusal number " + LiveSearches.MostAsks, failed.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailure_NamesTheTestsOwnMails_AndNoOther()
    {
        string own = LiveOutlookTestMailer.TaggedSubject("run1", "unread");
        FailException failed = Assert.Throws<FailException>(() => Ask(
            refusals: 1,
            () => Refusal("cannot read " + SearchRefusalTexts.Quote("The board's minutes") + " and " + SearchRefusalTexts.Quote(own), null, "The board's minutes", null, own)));

        Assert.DoesNotContain("minutes", failed.Message, StringComparison.Ordinal);
        Assert.Contains("(a subject) and " + SearchRefusalTexts.Quote(own), failed.Message, StringComparison.Ordinal);
    }

    /// <summary>One question, refused <paramref name="refusals"/> times before it is answered.</summary>
    private string Ask(int refusals, Func<SearchRefusedException> refusal)
    {
        return LiveSearches.WhenReady(
            () => ++_asked <= refusals ? throw refusal() : "the answer",
            wait => _waited.Add(wait.TotalSeconds));
    }

    private static SearchRefusedException Refusal(string message, int? againInSeconds, params string?[] subjects)
    {
        return new SearchRefusedException(
            new SearchRefusal
            {
                Reason = "made up",
                AskAgainInSeconds = againInSeconds,
                Mails = subjects.Select(s => new MissingMailView { Subject = s }).ToList(),
            },
            message);
    }
}
