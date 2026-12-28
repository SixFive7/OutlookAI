using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the repair <c>keep_all_mail</c> leads to (question 260), on the Exchange test machine and its test account alone: after an
/// account is set to keep all its mail and Outlook was restarted, does the older mail come, how long does that take, and what do
/// Outlook's folder counts show meanwhile.
/// <para>
/// The test account keeps no mail, because every run removes what it made. So the test sends itself a few mails and dates them back;
/// has Outlook throw them away by the shortest period, which Microsoft says is done on the PC alone; and then writes what the repair
/// writes, by the product's own writer. The repair itself is only looked at: with a yes it is not let through on this machine
/// (<see cref="T3.StdioHubOnlyGate"/>). How many of the mails are on the server is read from the test account's second entry in the
/// profile, which has no copy on the PC (<see cref="LiveMailboxIdentity"/>).
/// </para>
/// <para>
/// At its end the account keeps one year again, as this machine has it. A run that is cut off can leave the shortest period, and
/// its mails on the server alone; <see cref="PutRight"/> says what to do then.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchRepairs)]
[Trait("Category", "Live")]
public sealed class LiveOlderMailTests
{
    private const string Scenario = "the measurement of the older mail that Outlook fetches";

    private const string NothingShown = ", so this says nothing about the older mail";

    /// <summary>The line the test writes when the gate of its collection holds it back.</summary>
    internal const string NotRunLine =
        "NOT RUN: how older mail comes after a change is measured only in a run that selects this test alone - it changes the period of the test account and restarts Outlook - with "
        + "Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -RunTimeoutMinutes 240 -FilterSuffix '&FullyQualifiedName~LiveOlderMailTests'.";

    /// <summary>What the runner takes for artifacts that are left (<c>Get-ArtifactProof</c>), so that the next run sweeps this run's marker.</summary>
    internal const string NotProvenClean = "LEDGER SWEEP:";

    private const string PutRight =
        "To put it right: a live run on this machine given -Checkpoint, which brings its profile back, has Outlook download the mailbox anew, and removes by its marker what this run left.";

    /// <summary>The time a mail was received, PR_MESSAGE_DELIVERY_TIME, in UTC.</summary>
    private const string Received = "0E060040";

    private const int Mails = 12;

    /// <summary>What this machine's accounts keep (Docs/live-tier-on-the-vm.md, Q145).</summary>
    private static readonly OfflinePeriod Usual = OfflinePeriods.At(OfflinePeriods.IndexOf(12, 0));

    private static readonly OfflinePeriod Shortest = OfflinePeriods.At(0);

    private readonly LiveSearchRepairFixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly Stopwatch _clock = Stopwatch.StartNew();

    public LiveOlderMailTests(LiveSearchRepairFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    public void OlderMail_ComesAfterTheChangeAndARestart()
    {
        if (!_fixture.Begin(_output, NotRunLine))
        {
            return;
        }

        Assert.True(_fixture.Settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount, "this changes an account's period, and only the test account's may be changed");
        string? server = LiveMailboxIdentity.Current?.HubAliases.FirstOrDefault(a => a.IsCachedExchange != true)?.DisplayName;
        Assert.True(server != null, "the test account has no second entry that reads from the server" + NothingShown);

        try
        {
            Set(Usual);
            MakeOlderMails();
            Assert.True(
                Until(TimeSpan.FromMinutes(10), () => Listed(server!).Count(m => Age(server!, m.Id) is > 5) == Mails), "the server does not have the " + Mails + " older mails yet" + NothingShown);

            // The shortest period: Outlook drops them here, and the search says that this mailbox is not whole.
            Set(Shortest);
            Restart();
            Assert.True(Until(TimeSpan.FromMinutes(15), () => InboxOf(Hub) == 0), InboxOf(Hub) + " of the older mails are still on the PC under the shortest period" + NothingShown);
            Assert.True(InboxOf(server!) == Mails, "Outlook took older mails off the server as well");
            Say("the shortest period: " + Counts(server!));
            Using(service =>
            {
                AskedSearch refused = Ask(service, a => a.Reason == "keptOnlyPartly");
                Assert.True(refused.Reason == "keptOnlyPartly", refused.Describe());
                Assert.Equal(SearchFixNames.KeepAllMail, refused.Refused!.Refusal.Repair?.Arguments["fix"]);
                SearchFixOutcome shown = service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.KeepAllMail, StoreId = LiveIds.StoreId(service, Hub) });
                Say("fix_search, only looked at: " + shown.Status + ". " + shown.Message);
                Assert.Equal("needs_yes", shown.Status);
            });

            // What the repair writes, by what it writes it with, under the Outlook that runs. Outlook reads it at its next start.
            Set(OfflinePeriods.All);
            Using(service => Assert.Equal("outlookNotRestarted", Ask(service, a => a.Reason == "outlookNotRestarted").Reason));
            bool cameEarly = Until(TimeSpan.FromMinutes(2), () => InboxOf(Hub) > 0);
            Say("two minutes without a restart: " + (cameEarly ? "older mail came all the same. " : "no older mail came. ") + Counts(server!));

            Restart();
            Stopwatch since = Stopwatch.StartNew();
            string last = string.Empty;
            bool came = Until(TimeSpan.FromMinutes(45), () =>
            {
                string now = Counts(server!);
                if (now != last)
                {
                    Say(Seconds(since) + " s after the restart: " + now);
                    last = now;
                }

                return InboxOf(Hub) == Mails;
            });
            Say(came
                ? "all " + Mails + " older mails are listed " + Seconds(since) + " s after the restart"
                : InboxOf(Hub) + " of " + Mails + " older mails are listed 45 minutes after the restart");
            Assert.True(came, "after the change and a restart Outlook did not fetch the older mail in 45 minutes");

            // An answer goes on saying it, because Outlook does not say when it is done.
            Using(service =>
            {
                AskedSearch asked = Ask(service, a => a.Answer != null);
                Assert.True(asked.Answer != null, "a search does not answer once the older mail is here: " + asked.Describe());
                Assert.Contains(asked.Answer!.Advice ?? Array.Empty<string>(), a => a.Contains(SearchRefusalTexts.OlderMailStillComing(Hub), StringComparison.Ordinal));
            });
        }
        finally
        {
            Undo(server!);
        }
    }

    /// <summary>
    /// The period of before, and no mail of the run left. Outlook deletes only what it has here, so what is on the server alone would
    /// pass every sweep unseen: that is said in the words the runner reads as artifacts that are left.
    /// </summary>
    private void Undo(string server)
    {
        int? left = null;
        try
        {
            Set(Usual);
            Restart();
            Until(TimeSpan.FromMinutes(20), () => InboxOf(Hub) == InboxOf(server));
            _fixture.CleanUpHub();
            Until(TimeSpan.FromMinutes(10), () => (left = InboxOf(server)) == 0);
        }
        finally
        {
            if (left != 0)
            {
                _output.WriteLine(NotProvenClean + " " + (left?.ToString(CultureInfo.InvariantCulture) ?? "an unknown number of") + " mail(s) of this run may still be on the server, where no sweep sees them. " + PutRight);
            }
        }

        Assert.True(left == 0, "mails of this run are left on the server. " + PutRight);
    }

    /// <summary>Writes the test account's period, as the repair does and by the same writer.</summary>
    private void Set(OfflinePeriod period)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Folder, Scenario);
        AccountOfflinePeriodResult written = AccountOfflinePeriodWriter.Write(
            new LiveProfileSectionRegistry(LiveOutlookRestart.DefaultProfileName()!), Hub, period.Months, period.Days);
        Say("the test account keeps '" + period.Label + "': " + written.Outcome + ", it was (" + written.MonthsBefore + ", " + written.DaysBefore + ")");
        Assert.True(written.Succeeded, "the period of the test account was not written (" + written.Outcome + ")" + NothingShown);
    }

    private void Restart()
    {
        Assert.True(LiveOutlookRestart.Restart(_fixture.Settings, Scenario, Say) != null, "Outlook was not restarted" + NothingShown);
        (int? months, int? days) = MailboxOfflinePeriods.TryRead(LiveOutlookRestart.DefaultProfileName())?.PeriodOf(Hub) ?? (null, null);
        Say("the period after the restart: (" + months + ", " + days + ")");
    }

    /// <summary>
    /// Mails of the run, dated back ten to three hundred days: older than the shortest period, which is three days, and within the
    /// year this machine keeps. A third of them has 2 MB with it, so that the time says something about size too.
    /// </summary>
    private void MakeOlderMails()
    {
        string attachment = Path.Combine(Path.GetTempPath(), _fixture.RunMarker + ".bin");
        try
        {
            // Of chance, so that nothing on the way makes it smaller.
            File.WriteAllBytes(attachment, RandomNumberGenerator.GetBytes(2 * 1024 * 1024));
            for (int n = 1; n <= Mails; n++)
            {
                LiveOutlookTestMailer.SendSelfMail(
                    Hub, LiveOutlookTestMailer.TaggedSubject(_fixture.RunMarker, "older" + n.ToString(CultureInfo.InvariantCulture)), "An ordinary mail of a test.", n % 3 == 0 ? attachment : null);
            }
        }
        finally
        {
            File.Delete(attachment);
        }

        int polls = 0;
        bool here = Until(TimeSpan.FromSeconds(LiveInboxArrival.DeadlineSeconds), () =>
        {
            LiveInboxArrival.NudgeIfDue(polls++);
            return InboxOf(Hub) == Mails;
        });
        Assert.True(here, InboxOf(Hub) + " of the " + Mails + " mails of the run came into the Inbox" + NothingShown);

        int older = 0;
        foreach ((string label, string id) in Listed(Hub))
        {
            DateTime wanted = DateTime.UtcNow.AddDays(-10 - (290.0 * older++ / (Mails - 1)));
            string answer = OutlookAsks.SpoilProperty(Hub, id, _fixture.RunMarker, Received, wanted);
            Assert.True(
                Age(Hub, id) is double days && Math.Abs(days - (DateTime.UtcNow - wanted).TotalDays) < 1,
                label + " could not be dated back (" + answer + "), it says " + OutlookAsks.Property(Hub, id, Received) + NothingShown);
        }

        Say(Mails + " mails of the run are dated back ten to three hundred days");
    }

    /// <summary>How many days ago this entry says the mail was received, or null when it does not say it.</summary>
    private static double? Age(string entry, string id) =>
        DateTime.TryParse(OutlookAsks.Property(entry, id, Received), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTime received)
            ? (DateTime.UtcNow - received).TotalDays
            : null;

    /// <summary>The run's mails in the Inbox of this entry: the test account's own copy, or the server through its second entry.</summary>
    private IReadOnlyList<(string Label, string Id)> Listed(string entry) => OutlookAsks.Marked(entry, 6, _fixture.RunMarker);

    private int InboxOf(string entry) => Listed(entry).Count;

    private string Counts(string server)
    {
        IReadOnlyDictionary<string, int> here = OutlookAsks.FolderCounts(Hub);
        IReadOnlyDictionary<string, int> there = OutlookAsks.FolderCounts(server);
        return InboxOf(Hub) + " of the run's mails here and " + InboxOf(server) + " on the server; the folders' own counts add up to " + here.Values.Sum() + " here and "
            + there.Values.Sum() + " on the server";
    }

    /// <summary>With a mail service of its own, gone before Outlook is ended: one that lives on holds Outlook.</summary>
    private static void Using(Action<MailService> work)
    {
        using MailService service = LiveMailServices.CreateDefault();
        work(service);
    }

    private AskedSearch Ask(MailService service, Predicate<AskedSearch> enough) => AskedSearch.Until(
        service, new SearchRequest { Query = _fixture.RunMarker, StoreId = LiveIds.StoreId(service, Hub), Top = 50 }, enough, TimeSpan.FromMinutes(10), Say);

    private static bool Until(TimeSpan atMost, Func<bool> so)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(atMost);
        while (!so())
        {
            if (!budget.HasTimeLeft)
            {
                return false;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }

        return true;
    }

    private static string Seconds(Stopwatch since) => since.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture);

    private void Say(string line) => _output.WriteLine((_clock.ElapsedMilliseconds / 1000.0).ToString("000.0", CultureInfo.InvariantCulture) + " " + line);
}
