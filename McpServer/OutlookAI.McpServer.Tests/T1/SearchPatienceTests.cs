// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How long a search goes on waiting (<see cref="SearchPatience"/>): each thing for as long as it is known to take, and no longer.
/// What a search does with it is in <see cref="SearchWaitsTests"/>.
/// </summary>
public sealed class SearchPatienceTests
{
    private static readonly DateTime Start = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    private readonly SearchPatience _patience = new();

    /// <summary>The pause, in seconds, after a look that ended so many seconds after the start and took <paramref name="looking"/>; null when the refusal stands.</summary>
    private double? After(double seconds, double looking, params SearchWait[] waits) =>
        _patience.NextPause(waits, Start.AddSeconds(seconds - looking), Start.AddSeconds(seconds))?.TotalSeconds;

    private double? After(double seconds, params SearchWait[] waits) => After(seconds, 0, waits);

    private static SearchWait Look(int number, int seconds, string folder = "the Inbox", int? heldAtStep = null) =>
        SearchWait.ForLook(new LookUnderWay(folder, number, seconds, heldAtStep));

    [Fact]
    public void AChange_HasTheTimeAChangeTakes_FromWhenItWasFirstWaitedFor()
    {
        Assert.Equal(5, After(3, SearchWait.ForAChange));
        Assert.Equal(5, After(8, SearchWait.ForAChange));
        Assert.Equal(2, After(41, SearchWait.ForAChange));
        Assert.Null(After(43, SearchWait.ForAChange));
    }

    /// <summary>Outlook serves one caller at a time, so a look that took long is followed by a pause that is as long.</summary>
    [Fact]
    public void APause_IsAsLongAsTheLookBeforeIt_AndNoLongerThanWhatIsLeft()
    {
        Assert.Equal(12, After(12, 12, SearchWait.ForAChange));
        Assert.Equal(6, After(46, 22, SearchWait.ForAChange));
        Assert.Equal(3, After(60, 22, SearchWait.ForReadingAgain(3)));
    }

    [Fact]
    public void WhatChangesAfterSomethingElseWasWaitedFor_HasItsTimeAnew()
    {
        Assert.Equal(5, After(0, SearchWait.ForAChange));
        Assert.Equal(5, After(39, SearchWait.ForReadingAgain(130)));
        Assert.Equal(5, After(100, SearchWait.ForAChange));
        Assert.Equal(1, After(139, SearchWait.ForAChange));
        Assert.Null(After(140, SearchWait.ForAChange));
    }

    /// <summary>A mail that comes in is a change and then one to take in, and in a busy mailbox so is the next: all of them together have the time of one.</summary>
    [Fact]
    public void ChangesAndWhatIsTakenIn_HaveOneTimeTogether_HoweverTheyTakeTurns()
    {
        for (int seconds = 0; seconds < 40; seconds += 5)
        {
            Assert.Equal(5, After(seconds, seconds % 10 == 0 ? SearchWait.ForAChange : SearchWait.ForTakingIn(1)));
        }

        Assert.Null(After(40, SearchWait.ForAChange));
        Assert.Null(After(40, SearchWait.ForTakingIn(1)));
    }

    /// <summary>A mail that is asked for while another is read again has its own time. A third is not waited for any more.</summary>
    [Fact]
    public void ReadingAgain_HasTheTimeOfTwoReadings_WhateverIsWaitedForBetweenThem()
    {
        Assert.Equal(5, After(0, SearchWait.ForReadingAgain(130)));
        Assert.Equal(5, After(130, SearchWait.ForAChange));
        Assert.Equal(5, After(170, SearchWait.ForReadingAgain(130)));
        Assert.Equal(2, After(258, SearchWait.ForReadingAgain(42)));
        Assert.Null(After(260, SearchWait.ForReadingAgain(130)));
    }

    [Fact]
    public void ALook_IsWaitedForUntilItIsDone_AndSoIsTheOneAfterReadingAgain_ButNoThird()
    {
        Assert.Equal(300, After(0, Look(1, 300)));
        Assert.Equal(60, After(300, Look(1, 60)));
        Assert.Equal(10, After(500, Look(2, 10)));
        Assert.Equal(5, After(520, Look(3, 300)));
        Assert.Null(After(560, Look(4, 300)));
    }

    /// <summary>
    /// A look stands aside for every other call, so calls that follow each other without a gap would keep it from its first step for ever. Each step it
    /// takes gives it its time anew, and so does one that is at work, however long that takes.
    /// </summary>
    [Fact]
    public void ALookThatGetsNoTurn_IsWaitedForAsLongAsTheLongestTakes()
    {
        Assert.Equal(10, After(0, Look(1, 10, heldAtStep: 0)));
        Assert.Equal(10, After(290, Look(1, 10, heldAtStep: 0)));
        Assert.Equal(10, After(300, Look(1, 10, heldAtStep: 1)));
        Assert.Equal(10, After(599, Look(1, 10, heldAtStep: 1)));
        Assert.Equal(10, After(600, Look(1, 10)));
        Assert.Equal(10, After(2_000, Look(1, 10)));
        Assert.Equal(10, After(2_010, Look(1, 10, heldAtStep: 2)));
        Assert.Equal(10, After(2_309, Look(1, 10, heldAtStep: 2)));
        Assert.Null(After(2_310, Look(1, 10, heldAtStep: 2)));
    }

    /// <summary>Each folder by itself: a mailbox can have several large ones.</summary>
    [Fact]
    public void LooksAtOtherFolders_AreNotCountedTogether()
    {
        foreach ((int number, string folder) in new[] { (1, "Inbox"), (2, "Sent Items"), (3, "Archive"), (4, "inbox") })
        {
            Assert.Equal(80, After(number * 100, Look(number, 80, folder)));
        }

        Assert.Equal(5, After(500, Look(5, 80, "INBOX")));
    }

    [Fact]
    public void OfSeveralMailboxes_TheFirstThatCanBeOverEndsThePause_AndOneWhoseTimeIsOverEndsTheWaiting()
    {
        Assert.Equal(5, After(0, Look(1, 300), SearchWait.ForAChange));
        Assert.Equal(3, After(5, SearchWait.ForReadingAgain(3), Look(1, 295)));
        Assert.Equal(5, After(8, SearchWait.ForAChange, Look(1, 292)));
        Assert.Null(After(48, SearchWait.ForAChange, Look(1, 252)));
    }

    /// <summary>A few mails have just come in. Many are an index that is being built, and nobody waits 40 seconds for that.</summary>
    [Theory]
    [InlineData(50, 50, true)]
    [InlineData(51, 51, false)]
    [InlineData(190, 180, false)]
    [InlineData(190, 170, false)]
    [InlineData(190, 160, true)]
    [InlineData(100_000, 40, true)]
    public void MailsThatAreTakenIn_AreWaitedForOnlyWhenTheRestFitsInTheTime(long first, long afterFiveSeconds, bool goesOn)
    {
        Assert.Equal(5, After(0, SearchWait.ForTakingIn(first)));
        Assert.Equal(goesOn ? 5.0 : (double?)null, After(5, SearchWait.ForTakingIn(afterFiveSeconds)));
    }

    [Fact]
    public void TheMailsOfAllMailboxes_CountTogether_AndHaveTheTimeAChangeHas()
    {
        Assert.Equal(5, After(0, SearchWait.ForTakingIn(30), SearchWait.ForTakingIn(30)));
        Assert.Null(After(5, SearchWait.ForTakingIn(30), SearchWait.ForTakingIn(30)));

        SearchPatience few = new();
        Assert.NotNull(few.NextPause(new[] { SearchWait.ForTakingIn(1) }, Start, Start));
        Assert.Equal(1, few.NextPause(new[] { SearchWait.ForTakingIn(1) }, Start.AddSeconds(39), Start.AddSeconds(39))!.Value.TotalSeconds);
        Assert.Null(few.NextPause(new[] { SearchWait.ForTakingIn(1) }, Start.AddSeconds(40), Start.AddSeconds(40)));
    }
}
