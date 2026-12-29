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
/// writes, by the product's own writer. The repair itself is only held back once here, and through the server this machine
/// does not let it through at all (<see cref="T3.StdioHubOnlyGate"/>). How many of the mails are on the server is asked of the server (<see cref="MapiMailbox"/>). The
/// test account's second entry in the profile does not say it, though Outlook calls it online: under the shortest period it listed none of twelve mails that
/// were all still on the server (measured on 2026-12-29).
/// </para>
/// <para>
/// At its end the account keeps what it kept before, and after each step every other account's settings are what they were. Mails that
/// are on the server alone by then go in the sweep that ends every run on this machine, which deletes there too (<see cref="ServerCopySweep"/>).
/// A run that is cut off leaves them to the next one's, and can leave the shortest period: a run given -Checkpoint brings the profile back.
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

    /// <summary>The time a mail was received, PR_MESSAGE_DELIVERY_TIME, in UTC.</summary>
    private const string Received = "0x0E060040";

    private const int Mails = 12;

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
    public async Task OlderMail_ComesAfterTheChangeAndARestart()
    {
        if (!_fixture.Begin(_output, NotRunLine))
        {
            return;
        }

        Assert.True(_fixture.Settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount, "this changes an account's period, and only the test account's may be changed");
        ServerMails server = new(LiveOutlookTestMailer.ReadStoreAddress(Hub), _fixture.RunMarker);
        LiveProfileSectionRegistry profile = Profile();
        AccountCaching found = AccountCachedMode.Read(profile.ReadSections(), Hub) ?? throw new InvalidOperationException("the profile holds no section of the test account's, or more than one");
        OfflinePeriod before = found.Period ?? throw new InvalidOperationException("the test account's offline period is not one of Outlook's eleven");
        Assert.True(before == OfflinePeriods.All || before.Months >= 12, "the test account keeps '" + before.Label + "', and the mails of this test go back three hundred days" + NothingShown);
        string others = LiveAccountSettings.OfTheOthers(profile, Hub);
        Say("the test account keeps '" + before.Label + "' before anything is changed");

        void Set(OfflinePeriod period)
        {
            Write(period);
            Assert.Equal(others, LiveAccountSettings.OfTheOthers(Profile(), Hub));
        }

        void Restart()
        {
            RestartOutlook();
            Assert.Equal(others, LiveAccountSettings.OfTheOthers(Profile(), Hub));
        }

        try
        {
            MakeOlderMails();
            Assert.True(
                Until(TimeSpan.FromMinutes(10), () => server.Older() == Mails), "the server does not have the " + Mails + " older mails yet, but " + server.Older() + NothingShown);

            // The shortest period: Outlook drops them here, and the search says that this mailbox is not whole.
            Set(Shortest);
            Restart();
            Assert.True(Until(TimeSpan.FromMinutes(15), () => InboxOf(Hub) == 0), InboxOf(Hub) + " of the older mails are still on the PC under the shortest period" + NothingShown);
            Assert.True(server.Older() == Mails, "Outlook took older mails off the server as well: " + server.Older() + " of " + Mails + " are left");
            Say("the shortest period: " + Counts(server));
            Using(service =>
            {
                AskedSearch refused = Ask(service, a => a.Reason == "keptOnlyPartly");
                Assert.True(refused.Reason == "keptOnlyPartly", refused.Describe());
                Assert.Equal(SearchFixNames.KeepAllMail, refused.Refused!.Refusal.Repair?.Arguments["fix"]);
                Say("fix_search, held back: " + RepairAsks.HeldBack(service, new SearchFixRequest { Fix = SearchFixNames.KeepAllMail, StoreId = LiveIds.StoreId(service, Hub) }));
            });

            // What the repair writes, by what it writes it with, under the Outlook that runs. Outlook reads it at its next start.
            Set(OfflinePeriods.All);
            Using(service => Assert.Equal("outlookNotRestarted", Ask(service, a => a.Reason == "outlookNotRestarted").Reason));
            bool cameEarly = Until(TimeSpan.FromMinutes(2), () => InboxOf(Hub) > 0);
            Say("two minutes without a restart: " + (cameEarly ? "older mail came all the same. " : "no older mail came. ") + Counts(server));

            Restart();
            Stopwatch since = Stopwatch.StartNew();

            // Beside the count, because a search waits inside for what comes by itself.
            Task meanwhile = Task.Run(() => Using(NoSilentAnswerWhileMailIsMissing));
            int last = -1;
            bool came = false;

            // By itself first: on 2026-12-29 it was all here after 155 s in one run, and none of it after 45 minutes in the next. Then what a refused search
            // tells the user to do, one step at a time, so that the output says which of them brings it.
            foreach ((string way, Func<string> take, int minutes) in new (string, Func<string>, int)[]
            {
                ("by itself", () => "nothing is done", 15),
                ("after its folder is shown", () => OutlookAsks.ShowInbox(Hub, update: false), 5),
                ("after Update Folder", () => OutlookAsks.ShowInbox(Hub, update: true), 10),
                ("after one more restart", () =>
                {
                    Restart();
                    return "Outlook was restarted";
                }, 10),
            })
            {
                IReadOnlyDictionary<uint, DateTime> stood = Synchronised(server);
                Say(Seconds(since) + " s after the restart, " + way + ": " + take());
                came = Until(TimeSpan.FromMinutes(minutes), () =>
                {
                    int here = InboxOf(Hub);
                    if (here != last)
                    {
                        Say(Seconds(since) + " s after the restart: " + Counts(server));
                        last = here;
                    }

                    return here == Mails;
                });
                Say(Seconds(since) + " s after the restart, " + way + ": " + (came ? "all" : InboxOf(Hub) + " of") + " " + Mails + " older mails are listed");
                SayWhetherItSynchronised(way, stood, Synchronised(server));
                await meanwhile.WaitAsync(TimeSpan.FromMinutes(10));
                if (came)
                {
                    break;
                }
            }

            if (!came)
            {
                // The product says that this can take hours, so this is a result and no fault.
                Say("NOT SHOWN: that the older mail comes back. It did not within the time given, whatever was done.");
                return;
            }

            // The server says how much it holds, so the answer has nothing more to say once all of it is here.
            Using(service =>
            {
                AskedSearch asked = Ask(service, a => a.Answer != null && !SaysMailIsMissing(a));
                Assert.True(asked.Answer != null && !SaysMailIsMissing(asked), "a search still says that mail is missing once the older mail is here: " + asked.Describe());

                // Beside them the marker finds each mail's copy among the sent mails, and the attachments, which are hits of their own.
                Say("the hits: " + ByPlace(asked.Answer!));
                Assert.Equal(Mails, asked.Answer!.Hits.Count(h => !h.IsAttachmentHit && h.ReceivedUtc < DateTime.UtcNow.AddDays(-5)));
            });
        }
        finally
        {
            Write(before);
            Restart();
            AccountCaching? now = AccountCachedMode.Read(Profile().ReadSections(), Hub);
            Say("at the end the test account keeps '" + now?.Period?.Label + "', and its box \"Download shared folders\" is " + (now?.SharedFolders == true ? "on" : "off"));
            Assert.Equal((found.Period, found.SharedFolders, found.IsCached), (now?.Period, now?.SharedFolders, now?.IsCached));
        }
    }

    /// <summary>
    /// While older mail is on the server alone, a search says so: it is held back once with the number of mails, and the same one again
    /// answers beside that number. Asked until the mail is here; an answer without a word counts only when mail was missing after it too.
    /// </summary>
    private void NoSilentAnswerWhileMailIsMissing(MailService service)
    {
        int seen = 0;
        while (InboxOf(Hub) < Mails && seen < 4)
        {
            AskedSearch asked = Ask(service, _ => true);
            int here = InboxOf(Hub);
            Say("with " + here + " of " + Mails + " older mails here: " + (asked.Answer?.NotOnThisPc ?? asked.Reason ?? "answered without a word about the server")
                + (asked.Answer == null ? string.Empty : " The hits: " + ByPlace(asked.Answer)));
            Assert.True(here == Mails || SaysMailIsMissing(asked), "a search answered as if all mail were here: " + asked.Describe());
            seen++;
        }

        Say(seen == 0 ? "NOT SHOWN: a search while older mail was still on the server alone. It was here before the first one." : seen + " search(es) while older mail was on the server alone");
    }

    /// <summary>How many hits there are in each folder, by what they are and what found them, and which mails gave more than one; a mail here has one attachment at most.</summary>
    private static string ByPlace(SearchOutcome answer) => string.Join(", ", answer.Hits
        .GroupBy(h => (h.IsAttachmentHit ? "attachment" : h.ItemClass ?? "mail") + " in " + h.Folder + " from " + h.Source + (h.ReceivedUtc < DateTime.UtcNow.AddDays(-5) ? ", older" : string.Empty))
        .Select(g => g.Count() + " " + g.Key + string.Concat(g.GroupBy(h => h.Subject?[(h.Subject.LastIndexOf(' ') + 1)..]).Where(m => m.Count() > 1)
            .Select(m => ", " + m.Key + " " + m.Count() + " times"))));

    /// <summary>Whether it was refused, or its answer says that mail is on the server alone or may be.</summary>
    private bool SaysMailIsMissing(AskedSearch asked) => asked.Refused != null || asked.Answer!.NotOnThisPc != null
        || asked.Answer.Advice?.Any(a => a.Contains(SearchRefusalTexts.OlderMailStillComing(Hub), StringComparison.Ordinal)) == true;

    /// <summary>Writes the test account's period, as the repair does and by the same writer.</summary>
    private void Write(OfflinePeriod period)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Folder, Scenario);
        AccountCachedModeResult written = AccountCachedMode.Write(Profile(), Hub, period, sharedFolders: null);
        Say("the test account keeps '" + period.Label + "': " + written.Outcome + ", it was (" + written.Before?.Months + ", " + written.Before?.Days + ")");
        Assert.True(written.Succeeded, "the period of the test account was not written (" + written.Outcome + ")" + NothingShown);
    }

    private static LiveProfileSectionRegistry Profile() => new(LiveOutlookRestart.DefaultProfileName() ?? throw new InvalidOperationException("no default Outlook profile"));

    private void RestartOutlook()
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
            LiveOutlookTestMailer.SetTimeReceived(Hub, id, _fixture.RunMarker, DateTime.UtcNow.AddDays(-10 - (290.0 * older++ / (Mails - 1))));
            Assert.True(Age(Hub, id) is >= 10 and < 301, label + " was dated back, and says " + OutlookAsks.Property(Hub, id, Received) + NothingShown);
        }

        Say(Mails + " mails of the run are dated back ten to three hundred days");
    }

    /// <summary>How many days ago this entry says the mail was received, or null when it does not say it.</summary>
    private static double? Age(string entry, string id) =>
        DateTime.TryParse(OutlookAsks.Property(entry, id, Received), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTime received)
            ? (DateTime.UtcNow - received).TotalDays
            : null;

    /// <summary>The run's mails in this Inbox as Outlook lists them.</summary>
    private IReadOnlyList<(string Label, string Id)> Listed(string entry) => OutlookAsks.Marked(entry, 6, _fixture.RunMarker);

    private int InboxOf(string entry) => Listed(entry).Count;

    /// <summary>The times kept with the Inbox in this PC's copy, so that "nothing came" can be told apart from "the folder was not brought up to date".</summary>
    private IReadOnlyDictionary<uint, DateTime> Synchronised(ServerMails server)
    {
        Say("Outlook's status bar: " + OutlookAsks.StatusBar());
        try
        {
            (IReadOnlyDictionary<uint, DateTime> times, int? items) = MapiMailbox.Use(
                server.Mailbox.Profile, server.Mailbox.StoreId, onServer: false, forWriting: false, m => m.FolderState(OutlookAsks.InboxName(Hub)));
            Say("the Inbox's copy on this PC holds " + items + " items");
            return times;
        }
        catch (InvalidOperationException ex)
        {
            // What this adds to the measurement is worth less than the measurement.
            Say("the times of the Inbox's copy on this PC could not be read: " + ex.GetBaseException().Message);
            return new Dictionary<uint, DateTime>();
        }
    }

    private void SayWhetherItSynchronised(string way, IReadOnlyDictionary<uint, DateTime> before, IReadOnlyDictionary<uint, DateTime> after)
    {
        string[] moved = after.Where(t => !before.TryGetValue(t.Key, out DateTime stood) || stood != t.Value)
            .Select(t => "0x" + t.Key.ToString("X8", CultureInfo.InvariantCulture) + " to " + t.Value.ToString("HH:mm:ss", CultureInfo.InvariantCulture)).ToArray();
        Say(way + ", of the " + after.Count + " times kept with the Inbox " + (moved.Length == 0 ? "none moved" : "these moved: " + string.Join(", ", moved)) + ". It is "
            + DateTime.UtcNow.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + " UTC");
    }

    private string Counts(ServerMails server) =>
        InboxOf(Hub) + " of the older mails here and " + server.Older() + " on the server; the folders' own counts add up to " + OutlookAsks.FolderCounts(Hub).Values.Sum()
            + " here and " + server.EverythingThere() + " items are on the server";

    /// <summary>What the server holds of the test account, asked anew at each call: no copy on the PC, whichever entry of the profile shows it, answers this.</summary>
    private sealed record ServerMails((string Profile, byte[] StoreId) Mailbox, string Marker)
    {
        /// <summary>The mails of the run that the test dated back: a copy among the sent mails is of today.</summary>
        public int Older() => Items().Count(i => LiveOutlookTestMailer.CarriesSubjectTag(i.Subject) && i.Subject!.Contains(Marker, StringComparison.Ordinal)
            && i.Received < DateTime.UtcNow.AddDays(-5));

        public int EverythingThere() => Items().Count();

        private IEnumerable<ServerItem> Items() =>
            MapiMailbox.Use(Mailbox.Profile, Mailbox.StoreId, onServer: true, forWriting: false, m => m.Read()).SelectMany(f => f.Items);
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
