// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;

using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the live tests ask search again (<see cref="LiveSearches"/>): a few times, while a refusal says that time helps or
/// gives the code the same call goes through with. Then the test fails with the refusal's words, without the subject of a mail that is
/// not the test's own. The output of the run has every refusal met on the way.
/// </summary>
public sealed class LiveSearchesTests
{
    private readonly List<double> _waited = new();
    private readonly List<string> _written = new();
    private readonly List<string?> _codes = new();
    private int _asked;

    [Fact]
    public void AnAnswer_IsTakenAtOnce()
    {
        Assert.Equal("the answer", Ask(refusals: 0, () => Refusal(Changing)));
        Assert.Equal((1, 0), (_asked, _waited.Count));
        Assert.Empty(_written);
    }

    [Fact]
    public void ARefusalThatTimeHelps_IsAskedAgain()
    {
        Assert.Equal("the answer", Ask(refusals: 2, () => Refusal(Changing)));
        Assert.Equal(new double[] { LiveSearches.SecondsBetween, LiveSearches.SecondsBetween }, _waited);
    }

    [Fact]
    public void ASearchHeldBackOnce_IsSentAgainAtOnceWithItsCode_AndIsWritten()
    {
        Assert.Equal("the answer", Ask(refusals: 1, () => Refusal(HeldBackException.Say("2 mails are not here.", Code), "notAllHereYet")));
        Assert.Equal((2, 0d), (_asked, Assert.Single(_waited)));
        Assert.Equal(new[] { null, Code }, _codes);
        Assert.Equal("[search] refused: notAllHereYet 1 time(s) and 0 s waited", Assert.Single(_written));
    }

    [Fact]
    public void ARefusalAfterThat_DoesNotCostTheCode()
    {
        Assert.Equal("the answer", Ask(refusals: 2, () => Refusal(_asked == 1 ? HeldBackException.Say("2 mails are not here.", Code) : Changing)));
        Assert.Equal(new[] { null, Code, Code }, _codes);
    }

    [Fact]
    public void ASearchThatIsHeldBackEachTime_FailsAfterTheLastAsk()
    {
        Assert.Throws<FailException>(() => Ask(refusals: int.MaxValue, () => Refusal(HeldBackException.Say("2 mails are not here.", Code))));
        Assert.Equal(LiveSearches.MostAsks, _asked);
    }

    [Fact]
    public void TheRefusalsBeforeAnAnswer_AreWritten_ByReason_WithoutTheirWords()
    {
        Assert.Equal("the answer", Ask(refusals: 3, () => Refusal(
            "cannot read " + SearchRefusalTexts.Quote("The board's minutes") + ". " + SearchRefusalTexts.Later, _asked == 2 ? "behind" : "changing", "The board's minutes")));
        Assert.Equal("[search] refused: changing 2 time(s) and 40 s waited, behind 1 time(s) and 20 s waited", Assert.Single(_written));
    }

    [Fact]
    public void TheRefusalsBeforeAFailure_AreWrittenToo()
    {
        Assert.Throws<FailException>(() => Ask(refusals: 2, () => Refusal(_asked == 1 ? Changing : "missing.", _asked == 1 ? "changing" : "missing")));
        Assert.Equal("[search] refused: changing 1 time(s) and 20 s waited, missing 1 time(s) and 0 s waited", Assert.Single(_written));
    }

    [Fact]
    public void ARefusalTimeDoesNotHelp_FailsAtOnce_WithItsWords()
    {
        FailException failed = Assert.Throws<FailException>(() => Ask(refusals: 1, () => Refusal("the mailbox is not in the index")));
        Assert.Contains("asked 1 time(s)", failed.Message, StringComparison.Ordinal);
        Assert.Contains("the mailbox is not in the index", failed.Message, StringComparison.Ordinal);
        Assert.Empty(_waited);
    }

    [Fact]
    public void ASearchThatStaysRefused_FailsWithTheLastRefusal()
    {
        FailException failed = Assert.Throws<FailException>(() => Ask(refusals: int.MaxValue, () => Refusal("refusal number " + _asked + ". " + SearchRefusalTexts.Later)));
        Assert.Equal((LiveSearches.MostAsks, LiveSearches.MostAsks - 1), (_asked, _waited.Count));
        Assert.Contains("refusal number " + LiveSearches.MostAsks, failed.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFailure_NamesTheTestsOwnMails_AndNoOther()
    {
        string own = LiveOutlookTestMailer.TaggedSubject("run1", "unread");
        FailException failed = Assert.Throws<FailException>(() => Ask(
            refusals: 1,
            () => Refusal("cannot read " + SearchRefusalTexts.Quote("The board's minutes") + " and " + SearchRefusalTexts.Quote(own), "changing", "The board's minutes", null, own)));

        Assert.DoesNotContain("minutes", failed.Message, StringComparison.Ordinal);
        Assert.Contains("(a subject) and " + SearchRefusalTexts.Quote(own), failed.Message, StringComparison.Ordinal);
    }

    /// <summary>One question, refused <paramref name="refusals"/> times before it is answered.</summary>
    private string Ask(int refusals, Func<SearchRefusedException> refusal)
    {
        return LiveSearches.WhenReady(
            code =>
            {
                _codes.Add(code);
                return ++_asked <= refusals ? throw refusal() : "the answer";
            },
            wait => _waited.Add(wait.TotalSeconds),
            _written.Add);
    }

    private const string Code = "5f0c2a9be1d34786a0b1c2d3e4f50617";

    private const string Changing = "mail has just changed. " + SearchRefusalTexts.Later;

    private static SearchRefusedException Refusal(string message, string reason = "changing", params string?[] subjects)
    {
        return new SearchRefusedException(
            new SearchRefusal
            {
                Reason = reason,
                Mails = subjects.Select(s => new MissingMailView { Subject = s }).ToList(),
            },
            message);
    }
}
