// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds how the live tests wait for mail they send to themselves.
/// <para>
/// On a test guest mail goes to a local sink and comes back through a POP3 fetch. One <c>SendAndReceive</c> right after
/// a send can finish its fetch before the sink has stored the mail, and then nothing asks again in time: the test times
/// out while its mail lies in the sink. So every wait asks Outlook again while it waits
/// (<see cref="LiveInboxArrival"/>). It does that only once the sink has been probed, and the probe stands in
/// <see cref="LiveStoreCountTripwire.EnsureBaseline"/>, which the fixture of every guarded collection calls, whatever
/// tests the filter selects.
/// </para>
/// <para>
/// The live tests do not run here, so these tests read their source. Nothing touches Outlook or a mailbox.
/// </para>
/// </summary>
public sealed class LiveDeliveryGuardTests
{
    [Fact]
    public void TheMachineGuards_AreArmedInTheFunnelEveryGuardedCollectionPasses()
    {
        string body = SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource("LiveStoreCountTripwire")), "public static void EnsureBaseline(", "    ", "LiveStoreCountTripwire");

        int freshness = body.IndexOf("LiveCorpusFreshness.EnsureFresh(settings);", StringComparison.Ordinal);
        int sink = body.IndexOf("LiveMailSink.EnsureReachable(settings);", StringComparison.Ordinal);
        int connect = body.IndexOf("OutlookComSession.Connect(", StringComparison.Ordinal);
        int outbox = body.IndexOf("LiveMailSink.EnsureOutboxDrained(", StringComparison.Ordinal);
        int census = body.IndexOf("Capture(WatchedStores(settings), \"baseline\"", StringComparison.Ordinal);
        int soundness = body.IndexOf("TripwireWatchSoundness.Require(", StringComparison.Ordinal);

        Assert.True(freshness >= 0, "EnsureBaseline does not arm the corpus freshness check");
        Assert.True(sink >= 0, "EnsureBaseline does not arm the mail-sink probe (and with it the delivery nudge)");
        Assert.True(outbox >= 0, "EnsureBaseline does not check that the Outbox is empty before anything sends");

        // The check of the settings comes first and touches nothing of the machine, so the T1 tests of it can reach it.
        // The sink is probed before Outlook is connected. The Outbox is read once Outlook is, and before the census:
        // before any collection sends.
        Assert.True(soundness >= 0 && soundness < freshness && soundness < sink, "the soundness gate must run first");
        Assert.True(sink < connect, "the sink must be probed before Outlook is connected");
        Assert.True(connect < outbox && outbox < census, "the Outbox must be checked after connecting and before the baseline census");
    }

    [Fact]
    public void NoFixtureArmsTheMachineGuardsOnItsOwn()
    {
        // One place only. When a fixture arms them itself, a filter that leaves that fixture out leaves the checks out
        // too.
        foreach (string type in LiveTypes("T2"))
        {
            if (type is "T2/LiveStoreCountTripwire" or "T2/LiveMailSink" or "T2/LiveCorpusFreshness")
            {
                continue;
            }

            string text = SourceText.LiveSource(type);
            Assert.False(
                text.Contains("LiveMailSink.EnsureReachable(", StringComparison.Ordinal)
                    || text.Contains("LiveMailSink.EnsureOutboxDrained(", StringComparison.Ordinal)
                    || text.Contains("LiveCorpusFreshness.EnsureFresh(", StringComparison.Ordinal),
                type + " arms a machine guard itself - arm it in LiveStoreCountTripwire.EnsureBaseline");
        }
    }

    [Fact]
    public void EveryLiveTestThatSendsMail_WaitsThroughTheNudgingHelper()
    {
        const string throughTheFixture = "_fixture." + nameof(LiveDraftsFixture.WaitForInboxArrival) + "(";
        Assert.Contains("LiveInboxArrival.WaitFor(", SourceText.LiveSource(nameof(LiveDraftsFixture)), StringComparison.Ordinal);
        List<string> offenders = new List<string>();
        int senders = 0;
        foreach (string type in LiveTypes("T2").Concat(LiveTypes("T3")))
        {
            if (type == "T2/LiveOutlookTestMailer")
            {
                continue;
            }

            string text = SourceText.LiveSource(type);
            if (!text.Contains("[Trait(\"Category\", \"Live\")]", StringComparison.Ordinal))
            {
                continue;
            }

            bool sends = text.Contains("SendSelfMail(", StringComparison.Ordinal)
                || text.Contains("CallToolAsync(\"send\"", StringComparison.Ordinal);
            if (!sends)
            {
                continue;
            }

            senders++;
            if (!text.Contains("LiveInboxArrival.", StringComparison.Ordinal) && !text.Contains(throughTheFixture, StringComparison.Ordinal))
            {
                offenders.Add(type + " (sends, and never waits through LiveInboxArrival)");
            }

            if (text.Contains("did not arrive in the hub Inbox", StringComparison.Ordinal))
            {
                offenders.Add(type + " (keeps a private copy of the arrival wait)");
            }
        }

        // A scan that finds no senders proves nothing.
        Assert.True(senders >= 10, "only " + senders + " live test class(es) send mail - the scan has stopped finding them");
        Assert.Empty(offenders);
    }

    [Fact]
    public void TheArrivalNudge_FiresOnTheFirstPollAndOnItsCadence()
    {
        // The request does nothing on a machine without a sink, so only the cadence can be held here: the first poll and every
        // NudgeEveryPolls-th after it.
        Assert.Equal(5, LiveInboxArrival.NudgeEveryPolls);
        string body = SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource("LiveInboxArrival")), "internal static void NudgeIfDue(", "    ", "LiveInboxArrival");
        Assert.Contains("pollsSoFar % NudgeEveryPolls == 0", body, StringComparison.Ordinal);
        Assert.Contains("LiveOutlookTestMailer.RequestDelivery();", body, StringComparison.Ordinal);
    }

    [Fact]
    public void OutlookIsAskedToDeliver_InOnePlace_AndOnlyWhereTheMailGoesToALocalSink()
    {
        // It sends and receives for every account of the profile. On the machine with a real mailbox beside the test account
        // that would send what lies in the Outbox of that mailbox.
        string[] places = LiveTypes("T2").Concat(LiveTypes("T3")).Concat(LiveTypes("Support"))
            .SelectMany(type => SourceText.Members(SourceText.LiveSource(type)))
            .Where(member => SourceText.CodeOnly(member.Text).Contains("SendAndReceive(", StringComparison.Ordinal))
            .Select(member => member.Name).ToArray();
        Assert.Equal(new[] { nameof(LiveOutlookTestMailer.RequestDelivery) }, places);

        string body = SourceText.CodeOnly(SourceText.Member(SourceText.LiveSource("LiveOutlookTestMailer"), nameof(LiveOutlookTestMailer.RequestDelivery), "LiveOutlookTestMailer"));
        int asked = body.IndexOf("if (!LiveMailSink.InUse)", StringComparison.Ordinal);
        Assert.True(asked >= 0 && asked < body.IndexOf("SendAndReceive(", StringComparison.Ordinal), "Outlook is asked to deliver before it is known where the mail goes");
    }

    [Fact]
    public void AMailThatStaysAway_IsLookedForInTheWholeStore_BeforeAnyCleanUpTakesItAway()
    {
        // The clean-up after a timeout takes the mail away, and with it the answer to where it stayed: with Outlook,
        // which never sent it, or on the mail server. So the wait itself says where the mail is: when it has
        // waited as long as is ordinary, and in the message of the timeout.
        Assert.True(LiveInboxArrival.RealServerDeadlineSeconds > LiveInboxArrival.DeadlineSeconds);
        string body = SourceText.MemberBody(SourceText.Lines(SourceText.LiveSource("LiveInboxArrival")), "internal static ComMailBrief WaitFor(", "    ", "LiveInboxArrival");
        Assert.Equal(3, body.Split("WhereItIs(hubStore, subject)").Length);
    }

    /// <summary>The types whose source is in one of the live tests' folders, as <see cref="SourceText.LiveSource"/> takes them.</summary>
    private static IEnumerable<string> LiveTypes(string folder)
    {
        return Directory.EnumerateFiles(Path.Combine(RepoPaths.TestProjectDir(), folder), "*.cs").Select(file => folder + "/" + SourceText.TypeIn(file)).Distinct();
    }
}
