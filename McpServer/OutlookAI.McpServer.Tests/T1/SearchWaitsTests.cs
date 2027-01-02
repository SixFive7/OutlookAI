// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;
using static OutlookAI.McpServer.Tests.T1.ThreadAnswerOrRefusalTests;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What comes by itself a search waits for inside the call, and then answers or refuses by what it finds at that moment, so that no answer
/// says "ask again in N seconds" for it. Nobody sleeps here: a pause moves the clock of the scene, and
/// <see cref="SearchWorld.DuringAPause"/> says what happened meanwhile. For how long each thing is waited for is in <see cref="SearchPatienceTests"/>.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchWaitsTests
{
    /// <summary>How long a mail that is never taken in keeps the first search over it waiting.</summary>
    private static readonly double UntilItIsUnreadable = (DifferenceWatch.AnnouncementTime + MailsReadAgain.Time).TotalSeconds;

    // ================================================================ a change Windows Search has not heard of

    [Fact]
    public void AMailThatWasFiledJustNow_IsWaitedFor_AndTheOneCallAnswersWithIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 3);
        Mail filed = world.Put(projects, "invoice a rule filed");
        world.DuringAPause = () =>
        {
            // The second look still finds it missing, and a mail that came in by then is in the answer too.
            if (world.Pauses.Count == 2)
            {
                world.Index(projects, filed);
                world.Put(inbox, "invoice that came in meanwhile", Noon.AddSeconds(8));
            }
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice that came in meanwhile", "invoice a rule filed" }, Subjects(service.Search(Request())));
        Assert.Equal(new double[] { 5, 5 }, world.Pauses);
    }

    /// <summary>The next look comes after as long as the last one took, so that Outlook is free for others half the time at least.</summary>
    [Fact]
    public void AfterALookThatTookLong_ThePauseIsAsLong()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder projects = inbox.Mailbox.Holding(world, "Projects", 3);
        Mail filed = world.Put(projects, "invoice a rule filed");
        world.Before = (step, nth) =>
        {
            if (step == "sweep" && nth == 1)
            {
                world.Now += TimeSpan.FromSeconds(12);
            }
        };
        world.DuringAPause = () => world.Index(projects, filed);
        using MailService service = world.Service();

        Assert.Single(service.Search(Request()).Hits);
        Assert.Equal(12, Assert.Single(world.Pauses));
    }

    [Fact]
    public void AnIndexThatChangesWhileItIsSearched_IsSearchedOnceItStandsStill()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        bool changing = true;
        world.Before = (step, _) =>
        {
            if (step == "count" && changing)
            {
                world.Leftover(inbox, "a mail that was deleted");
            }
        };
        world.DuringAPause = () => changing = false;
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Single(world.Pauses);
    }

    [Fact]
    public void ANewMailThatOutlookGaveInPart_IsSearchedOnceTheIndexHasIt()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail cut = world.Put(inbox, "a very long newsletter", cut: true);
        world.DuringAPause = () => world.Index(inbox, cut);
        using MailService service = world.Service();

        Assert.Empty(service.Search(Request()).Hits);
        Assert.Single(world.Pauses);
    }

    [Fact]
    public void ANewMailInDoubtThatStaysOut_IsCalledUnreadableByTheOneCall()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a very long newsletter", cut: true);
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        Assert.Equal((UntilItIsUnreadable, 1), (world.Pauses.Sum(), world.ReadAgain.Count));
    }

    // ================================================================ a mail that is read again, and a look at a large folder

    [Fact]
    public void AMailThatWasPassedOver_IsReadAgainWhileTheSearchWaits_AndIsInTheAnswer()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail damaged = world.Put(inbox, "Damaged invoice", Noon.AddDays(-9));
        world.DuringAPause = () =>
        {
            if (world.ReadAgain.Count > 0)
            {
                world.Index(inbox, damaged);
            }
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "Damaged invoice" }, Subjects(service.Search(Request())));

        // Until the difference is no change any more, and the time that reading again took.
        Assert.Equal(DifferenceWatch.AnnouncementTime.TotalSeconds + 5, world.Pauses.Sum());
        Assert.Single(world.ReadAgain);
    }

    [Fact]
    public void AMailThatStaysOut_IsCalledUnreadableByTheOneCall_WithItsRepair_AndTheNextOneWaitsForNothing()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("unreadableMails", SearchFixNames.MoveUnreadableMail, "nothing"), (refusal.Reason, (string)refusal.Repair!.Arguments["fix"], WaitsFor(refusal)));
        Assert.Equal((UntilItIsUnreadable, 1), (world.Pauses.Sum(), world.ReadAgain.Count));

        Assert.Equal("unreadableMails", Refused(service).Refusal.Reason);
        Assert.Equal(UntilItIsUnreadable, world.Pauses.Sum());
    }

    /// <summary>A look beside the searches goes on only while no search is at work, so the search that needs it has to stand aside.</summary>
    [Fact]
    public void ALargeFolder_IsLookedAtDuringThePause_AndTheSearchAnswersWhenThatIsDone()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-2));
        world.Leftover(inbox, "invoice that is gone");
        using MailService service = world.Service();
        Queue<Action> beside = new();
        service.Looker.Start = beside.Enqueue;
        service.MostMailsLookedAt = 5;
        int looks = 0;
        world.DuringAPause = () =>
        {
            if (beside.TryDequeue(out Action? look))
            {
                look();
                looks++;
            }
        };

        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
        Assert.Equal((1, FolderLooker.FewestSeconds), (looks, world.Pauses[^1]));
        Assert.Equal(DifferenceWatch.AnnouncementTime.TotalSeconds + FolderLooker.FewestSeconds, world.Pauses.Sum());
    }

    /// <summary>
    /// While another call of this server is at work no step of a look begins. When such calls follow each other without a gap the search refuses in the end,
    /// and the look goes on once they have ended.
    /// </summary>
    [Fact]
    public void ALargeFolderThatIsNotLookedAt_BecauseOtherCallsNeverStop_IsNotWaitedForWithoutEnd()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice that is there", Noon.AddDays(-2));
        world.Leftover(inbox, "invoice that is gone");
        using MailService service = world.Service();
        service.MostMailsLookedAt = 5;
        world.DuringAPause = () =>
        {
            Assert.InRange(world.Pauses.Count, 1, 100);
            Assert.True(world.Pauses.Sum() < DifferenceWatch.AnnouncementTime.TotalSeconds + 1
                || SpinWait.SpinUntil(() => service.Looker.HeldAtStep == 0, TimeSpan.FromSeconds(30)));
        };

        using (service.SomebodyWaits())
        {
            Assert.Equal("beingLookedAt", Refused(service).Refusal.Reason);
            Assert.Equal((0, 0), (service.Looker.Done, world.Times("mails")));
        }

        Assert.True(SpinWait.SpinUntil(() => service.Looker.Done == 1, TimeSpan.FromSeconds(30)));
        Assert.Equal(new[] { "invoice that is there" }, Subjects(service.Search(Request())));
    }

    // ================================================================ work of Windows Search

    [Fact]
    public void AnIndexThatIsBeingBuilt_IsNotWaitedFor_OnceTheFirstPauseShowsThatTheRestDoesNotFit()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 200);
        List<Mail> toCome = inbox.InIndex.Skip(10).ToList();
        inbox.InIndex.RemoveRange(10, 190);
        world.Windows = Working();
        void TakeIn(int mails)
        {
            inbox.InIndex.AddRange(toCome.Take(mails));
            toCome.RemoveRange(0, mails);
        }

        world.DuringAPause = () => TakeIn(10);
        using MailService service = world.Service();
        SearchRefusedException refused = Refused(service);
        Assert.Equal(("behind", 5), (refused.Refusal.Reason, Assert.Single(world.Pauses)));
        Assert.Contains("180 of the 200 mails to search in 'alice@example.com' are not in the index yet", refused.Message, StringComparison.Ordinal);
        Assert.Contains(" Search again later. ", refused.Message, StringComparison.Ordinal);

        // The same amount, taken in faster: the rest comes in while the search waits.
        world.DuringAPause = () => TakeIn(Math.Min(100, toCome.Count));
        Assert.Empty(service.Search(Request()).Hits);
        Assert.Equal(3, world.Pauses.Count);
    }

    /// <summary>Beside other work a mail that is passed over looks like one that is still to come, until it has had its time.</summary>
    [Fact]
    public void AFewMails_AreWaitedForAsLongAsAChangeTakes_AndThenTheyAreReadAgainToo()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail damaged = world.Put(inbox, "Damaged invoice", Noon.AddDays(-9));
        world.Windows = Working();
        world.DuringAPause = () =>
        {
            if (world.ReadAgain.Count > 0)
            {
                world.Index(inbox, damaged);
            }
        };
        using MailService service = world.Service();

        Assert.Equal(new[] { "Damaged invoice" }, Subjects(service.Search(Request())));
        Assert.Equal((DifferenceWatch.AnnouncementTime.TotalSeconds + 5, 1), (world.Pauses.Sum(), world.ReadAgain.Count));
    }

    [Fact]
    public void AMailThatStaysOutBesideOtherWork_IsWaitedForNoLongerThanItsReadingTakes()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        world.Windows = Working();
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service).Refusal;
        Assert.Equal(("behind", "nothing, and time helps", null), (refusal.Reason, WaitsFor(refusal), refusal.Repair));
        Assert.Equal((UntilItIsUnreadable, 1), (world.Pauses.Sum(), world.ReadAgain.Count));
    }

    // ================================================================ what does not come by itself

    /// <summary>Waiting for one mailbox helps nobody while another needs the user, or needs hours.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BesideAMailboxThatNeedsMoreThanAMoment_NothingIsWaitedFor(bool working)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Put(world.DataFile("Archive", indexed: false).Holding(world, "Inbox", 0), "a mail", Noon.AddDays(-9));
        world.Windows = working ? Working() : Idle();
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        Assert.Equal(("notInTheIndex", "Archive"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Store));
        Assert.Empty(world.Pauses);
    }

    [Theory]
    [InlineData(null, "windowsSearchDoesNotAnswer")]
    [InlineData(1, "windowsSearchPaused")]
    public void AWindowsSearchThatTakesNothingIn_IsNotWaitedFor(int? status, string reason)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = new WindowsSearchReading { Status = status, PausedReason = status == null ? 0 : 9, ItemsInIndex = 100, Error = status == null ? "no answer" : null };
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        Assert.Equal(reason, Refused(service).Refusal.Reason);
        Assert.Empty(world.Pauses);
    }

    // ================================================================ thread and fix_search

    [Fact]
    public void Thread_WaitsAsASearchDoes()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Folder projects = LacksAMail(world, archive.Mailbox);
        world.DuringAPause = () => world.Index(projects, projects.InOutlook[^1]);
        using MailService service = world.Service();

        Assert.Equal(new[] { "mail 1" }, service.Thread(Talk, asked.EntryId, null).Hits.Select(h => h.Subject));
        Assert.Single(world.Pauses);
    }

    /// <summary>The repair looks for itself, so it waits too when no search did before it.</summary>
    [Fact]
    public void ARepair_WaitsUntilItIsKnownWhichMailsCannotBeRead_AndMovesNoneBefore()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "Damaged offer", Noon.AddDays(-9));
        world.DuringAPause = () => { };
        using MailService service = world.Service();

        string would = RepairAsks.HeldBack(service, new SearchFixRequest { Fix = SearchFixNames.MoveUnreadableMail, FolderId = inbox.Id });

        Assert.StartsWith("1 mail in 'Inbox' of 'alice@example.com' that Windows Search cannot read would be moved", would, StringComparison.Ordinal);
        Assert.Contains("'Damaged offer'", would, StringComparison.Ordinal);
        Assert.Equal((UntilItIsUnreadable, 0), (world.Pauses.Sum(), world.Times("move")));
    }

    // ================================================================ nobody waits any more

    [Fact]
    public void ACallThatWasTakenBack_EndsItsWaiting()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        using MailService service = world.Service();
        using CancellationTokenSource taken = new();
        taken.Cancel();
        service.Pause = null;
        service.RequestToken = () => taken.Token;

        Assert.Throws<OperationCanceledException>(() => service.Search(Request()));
    }

    [Fact]
    public void InAServerThatCloses_ARefusalIsGivenAtOnce()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "a mail it has not taken in", Noon.AddDays(-9));
        using MailService service = world.Service();
        service.Pause = null;
        service.Looker.Dispose();

        Assert.Equal("behind", Refused(service).Refusal.Reason);
    }
}
