// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.RepairAsks;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair that sets an account to keep all its mail. It writes the account's own offline period and nothing else. Searches
/// go on refusing until Outlook has been restarted, because only then does Outlook read it. After that the server's own number
/// of mails says what is still to come, and where it cannot be asked every answer says for three days that older mail can
/// still be missing, whoever made the change.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class KeepAllMailTests
{
    private const string Alice = "alice@example.com";
    private const string Words = "Let Outlook keep all my mail, go ahead";
    private const string StillFetching = "Outlook may still be fetching older mail of 'alice@example.com', which this search cannot find yet.";

    /// <summary>
    /// An Exchange account that keeps a year of its mail, all of which the index holds; the service reads the made-up profile.
    /// </summary>
    private sealed class Scene : IDisposable
    {
        internal Scene(int months = 12, int days = 0, int mode = 700, int? policyMonths = null)
        {
            Account = World.Account(Alice, "AA10", "1a2b");
            World.PutIndexed(Account.Holding(World, "Inbox", 3), "invoice one", Noon.AddDays(-2), conversation: ThreadAnswerOrRefusalTests.Talk);
            World.Connect(mode);
            Section = World.Profile.AddAccount(Alice, months, days);
            Service = World.Service();
            Service.ReadOfflinePeriods = name =>
            {
                ReadProfiles.Add(name);
                return string.IsNullOrWhiteSpace(name) ? null : new MailboxOfflinePeriods(World.Profile.ReadSections(), policyMonths, null, SharedKeptWhole);
            };
        }

        internal SearchWorld World { get; } = new();

        internal Mailbox Account { get; }

        internal string Section { get; }

        internal MailService Service { get; }

        /// <summary>The names of the profiles whose periods were read.</summary>
        internal List<string?> ReadProfiles { get; } = new();

        /// <summary>Outlook's setting that shared mailboxes keep all their mail.</summary>
        internal bool SharedKeptWhole { get; set; }

        /// <summary>The user sets the account's period in Outlook, by hand.</summary>
        internal void SetByHand(int months) => World.Profile.AddAccount(Alice, months);

        /// <summary>What the answer to a search says of older mail that is still to come; one that is refused fails the test.</summary>
        internal string? StillComing(Mailbox? of = null) =>
            Service.Search(Request((of ?? Account).Id)).Advice?.SingleOrDefault(a => a.Contains("still be fetching", StringComparison.Ordinal));

        internal SearchFixRequest Ask(string? words = null, Mailbox? of = null) =>
            new() { Fix = SearchFixNames.KeepAllMail, StoreId = (of ?? Account).Id, UserDirection = words };

        internal SearchFixOutcome Fix(string? words = null, Mailbox? of = null) => Service.FixSearch(Ask(words, of));

        internal SearchFixRefusedException NotSet(string? words = Words, Mailbox? of = null) =>
            Assert.Throws<SearchFixRefusedException>(() => Fix(words: words, of: of));

        /// <summary>The profile is as it was.</summary>
        internal void NothingHappened() => Assert.Empty(World.Profile.Registry.Writes);

        internal void LeavingOutInstead(SearchFixRefusedException refused, Mailbox? of = null)
        {
            Assert.Equal(
                new Dictionary<string, object> { ["fix"] = SearchFixNames.LeaveMailboxOut, ["store_id"] = (of ?? Account).Id, ["other_fix_refused"] = true }.OrderBy(a => a.Key),
                refused.Instead!.Arguments.OrderBy(a => a.Key));
            Assert.EndsWith("Ask the user before you start it.", refused.Message, StringComparison.Ordinal);
        }

        public void Dispose() => Service.Dispose();
    }

    // ================================================================ what it does

    [Fact]
    public void HeldBack_ItSaysWhatTheUserHasToDoAndWhatIsNotKnown_AndWritesNothing()
    {
        using Scene scene = new();
        SearchRefusal refusal = Refused(scene.Service).Refusal;
        Assert.Equal("keptOnlyPartly", refusal.Reason);
        Assert.Equal((SearchFixNames.KeepAllMail, scene.Account.Id), (refusal.Repair!.Arguments["fix"], refusal.Repair.Arguments["store_id"]));

        string would = HeldBack(scene.Service, scene.Ask());

        Assert.StartsWith("The account of 'alice@example.com' would be set to keep all its mail on this PC", would, StringComparison.Ordinal);
        Assert.Contains("The user then has to restart Outlook. Until Outlook has been restarted, every search that covers this mailbox still refuses.", would, StringComparison.Ordinal);
        Assert.Contains("but it does not always start on it by itself.", would, StringComparison.Ordinal);
        Assert.Contains("Outlook fetches them when that folder is shown in it.", would, StringComparison.Ordinal);
        Assert.Contains("Where the server cannot be asked, every answer says for three days after the restart that older mail can still be missing from it.", would, StringComparison.Ordinal);
        Assert.Equal(TimeSpan.FromDays(3), OfflinePeriodHistory.OlderMailComesFor);
        scene.NothingHappened();
    }

    [Fact]
    public void AfterTheYes_TheAccountIsSetToAll_AndSearchesRefuseUntilOutlookIsRestarted()
    {
        using Scene scene = new();

        // Another server that looks between the two steps must not find a whole mailbox.
        scene.World.PeriodNotes.WhenWritten = () => Assert.Empty(scene.World.Profile.Writes);
        SearchFixOutcome done = AfterTheYes(scene.Service, scene.Ask());
        scene.World.PeriodNotes.WhenWritten = null;

        Assert.Equal("done", done.Status);
        Assert.StartsWith("The account of 'alice@example.com' is set to keep all its mail on this PC (it was 1 year). The user has to restart Outlook now. ", done.Message, StringComparison.Ordinal);
        Assert.Contains(SearchRefusalTexts.CanRunUnseen, done.Message, StringComparison.Ordinal);
        Assert.Contains("Where the server cannot be asked, every answer says for three days after the restart that older mail can still be missing from it.", done.Message, StringComparison.Ordinal);
        Assert.StartsWith("Do not restart Outlook yourself", Assert.Single(done.Advice!), StringComparison.Ordinal);
        Assert.Equal((0, 0), scene.World.Profile.PeriodOf(scene.Section));
        Assert.Equal(Alice, Assert.Single(scene.World.PeriodNotes.Notes).Key);

        SearchRefusedException waits = Refused(scene.Service);
        Assert.Equal(("outlookNotRestarted", null, null), (waits.Refusal.Reason, waits.Refusal.Repair, waits.Refusal.LeaveOut));
        Assert.Contains("The user has to restart Outlook. " + SearchRefusalTexts.CanRunUnseen, waits.Message, StringComparison.Ordinal);

        // Once more changes nothing.
        SearchFixRefusedException again = scene.NotSet();
        Assert.Equal("outlookNotRestarted", again.Reason);
        Assert.Contains("The user has to restart Outlook.", again.Message, StringComparison.Ordinal);
        Assert.Null(again.Instead);
        Assert.Single(scene.World.Profile.Writes); // the months: the days of a year are 0 already

        scene.World.Now += TimeSpan.FromHours(1);
        scene.World.RestartOutlook();
        Assert.Equal(new[] { "invoice one" }, Subjects(scene.Service.Search(Request())));
        Assert.Equal(StillFetching, scene.StillComing());
        Assert.Equal(SearchFixTexts.NothingToRepair, scene.NotSet().Reason);
    }

    // ================================================================ what is still to come after it

    /// <summary>The server holds what this PC holds, so all of it is here, whatever the days say. It is asked once a day.</summary>
    [Fact]
    public void WhenItsServerHoldsNoMore_NothingIsStillToCome_AndItIsNotAskedAgainThatDay()
    {
        using Scene scene = new();
        scene.Fix(words: Words);
        scene.World.RestartOutlook();
        scene.World.Servers[Alice] = new() { ["Inbox"] = scene.Account["Inbox"].InOutlook.Count, ["Sync Issues"] = 0 };

        Assert.Null(scene.StillComing());
        Assert.Equal(new[] { "invoice one" }, Subjects(scene.Service.Search(Request())));
        Assert.Equal(1, scene.World.ServersAsked);

        // The next mail is on the server first, and says nothing of older mail.
        scene.World.Servers[Alice]["Inbox"]++;
        Assert.Null(scene.StillComing());

        scene.World.Now += TimeSpan.FromDays(1);
        SearchRefusal refusal = Refused(scene.Service).Refusal;
        Assert.Equal(("notAllHereYet", 2), (refusal.Reason, scene.World.ServersAsked));
    }

    /// <summary>One mailbox's server says nothing: the other's number counts all the same, and the answer names the one.</summary>
    [Fact]
    public void WhereOneServerDoesNotSay_TheAnswerNamesThatMailbox_AndTheOthersNumberCounts()
    {
        const string Unsaid = "Not checked: whether all mail of 'Sales' is on this PC, because the server did not say how much it holds.";
        using Scene scene = new(months: 0);
        Folder sales = scene.World.Shared("Sales", "AA20", scene.Account).Holding(scene.World, "Inbox", 2);
        long here = scene.Account["Inbox"].InOutlook.Count;
        scene.World.Servers[Alice] = new() { ["Inbox"] = here };

        string Advice() => string.Join("|", scene.Service.Search(Request()).Advice ?? Array.Empty<string>());
        Assert.Contains(Unsaid, Advice(), StringComparison.Ordinal);
        Assert.DoesNotContain("Alice", Advice(), StringComparison.OrdinalIgnoreCase);
        Assert.Contains(Unsaid, Advice(), StringComparison.Ordinal);
        Assert.Equal(1, scene.World.ServersAsked);

        scene.World.Now += ServerCounts.AskAgainAfter;
        scene.World.Servers["Sales"] = new() { ["Inbox"] = sales.InOutlook.Count };
        Assert.DoesNotContain("Not checked", Advice(), StringComparison.Ordinal);
    }

    /// <summary>The library for it does not load then, so a fault of the server's would be looked for in vain.</summary>
    [Fact]
    public void WithA32BitOutlook_TheAnswerSaysThatTheServerCannotBeAsked_AndNotThatItDidNotSay()
    {
        Assert.Equal(ComServerFolders.OutlookIs32Bit, OutlookMapiLibrary.DoesNotLoad(OutlookMapiLibrary.BadExeFormat).Message);
        Assert.Equal("Outlook's MAPI library does not load", OutlookMapiLibrary.DoesNotLoad(126).Message);

        using Scene scene = new(months: 0);
        scene.World.NoServerBecause = ComServerFolders.OutlookIs32Bit;
        foreach (int asked in new[] { 1, 1 })
        {
            Assert.Contains(
                "Not checked: whether all mail of 'alice@example.com' is on this PC, because Outlook here is a 32-bit program, and OutlookAI cannot ask the server through one.",
                scene.Service.Search(Request()).Advice!);
            Assert.Equal(asked, scene.World.ServersAsked);
        }
    }

    /// <summary>
    /// What is on the server alone is named with its number and the folder most of it stands in, a folder this PC does not have among them.
    /// Such a search is held back once, like one of a mailbox Outlook is not connected for, and answered when it comes again with its code.
    /// </summary>
    [Fact]
    public void WhileItsServerHoldsMore_TheSearchSaysHowManyMailsThatAre_UntilTheyAreHere()
    {
        using Scene scene = new();
        scene.Fix(words: Words);
        scene.World.RestartOutlook();
        int here = scene.Account["Inbox"].InOutlook.Count;
        scene.World.Servers[Alice] = new() { ["Inbox"] = here + 1_234, ["Older/2019"] = 20 };

        SearchRefusedException held = Refused(scene.Service);
        Assert.Equal(("notAllHereYet", null, null), (held.Refusal.Reason, held.Refusal.Repair, held.Refusal.LeaveOut));
        Assert.StartsWith(
            "Held back once, and the call is valid: Mail that is on the server and not on this PC is not searched: 1,254 mails of 'alice@example.com', most of them in 'Inbox'. "
            + "Mail that was deleted or moved here in the last few minutes counts too, until Outlook has told the server. The rest Outlook should fetch by itself while it is open and connected",
            held.Message, StringComparison.Ordinal);
        Assert.Contains("the user can select that folder in Outlook, or let goto_folder show it", held.Message, StringComparison.Ordinal);

        // Some of it came in between the two calls: it is the same search all the same.
        scene.World.Servers[Alice]["Inbox"] = here + 1_000;
        SearchRequest again = Request();
        again.HeldBackCode = HeldBackAnswer.CodeIn(held.Message);
        SearchOutcome answer = scene.Service.Search(again);
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Equal("Mail that is on the server and not on this PC is not searched: 1,020 mails of 'alice@example.com', most of them in 'Inbox'.", answer.NotOnThisPc);
        Assert.Null(answer.Advice);

        // outlook_health compares what is here, and says beside it what is not.
        MailboxCheckView checkedOne = Assert.Single(scene.Service.CheckSearch(new SearchCheckScope()).Mailboxes!);
        Assert.Equal(
            ("complete", FormattableString.Invariant($"Not all mail of 'alice@example.com' is on this PC: its server holds 1,020 mails more, most of them in 'Inbox' ({here} of {here + 1_000:N0} are here).")),
            (checkedOne.Verdict, checkedOne.NotEstablished));

        // One folder that is whole by itself is searched without a word.
        scene.World.Servers[Alice] = new() { ["Inbox"] = here, ["Older/2019"] = 1 };
        Assert.Null(scene.Service.Search(Request(folderId: scene.Account["Inbox"].Id)).NotOnThisPc);
        string message = Refused(scene.Service).Message;
        Assert.Contains(": 1 mail of 'alice@example.com', in 'Older/2019'.", message, StringComparison.Ordinal);

        // Nobody can open a folder that Outlook does not have.
        Assert.Contains("Outlook does not have the folder 'Older/2019' itself: it is not in Outlook's folder list", message, StringComparison.Ordinal);
        Assert.Contains("When it was deleted here in the last few minutes, nothing is missing: the server has it until Outlook has told it.", message, StringComparison.Ordinal);
        Assert.DoesNotContain("select that folder", message, StringComparison.Ordinal);

        scene.World.Servers[Alice].Remove("Older/2019");
        answer = scene.Service.Search(Request());
        Assert.Equal((null, null), (answer.NotOnThisPc, answer.Advice));
    }

    /// <summary>A server that gives no answer changes nothing, and is not asked again at every search.</summary>
    [Fact]
    public void WhenItsServerGivesNoAnswer_TheDaysCount_AndItIsAskedAgainAfterAWhile()
    {
        using Scene scene = new();
        scene.Fix(words: Words);
        scene.World.RestartOutlook();

        Assert.Equal(StillFetching, scene.StillComing());
        Assert.Equal(StillFetching, scene.StillComing());
        Assert.Equal(1, scene.World.ServersAsked);

        scene.World.Now += ServerCounts.AskAgainAfter;
        scene.World.Servers[Alice] = new() { ["Inbox"] = scene.Account["Inbox"].InOutlook.Count };
        Assert.Null(scene.StillComing());
        Assert.Equal(2, scene.World.ServersAsked);
    }

    /// <summary>
    /// A mailbox whose period is too short is refused for that, whatever its server holds, and one whose period does not read answers
    /// when its server says that all of it is here.
    /// </summary>
    [Fact]
    public void ItsServerIsNotAskedOfAMailboxThatIsKeptInPart_AndSettlesOneWhosePeriodIsNotKnown()
    {
        using Scene scene = new();
        int here = scene.Account["Inbox"].InOutlook.Count;
        scene.World.Servers[Alice] = new() { ["Inbox"] = here };
        Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);
        Assert.Equal(0, scene.World.ServersAsked);

        scene.World.PeriodNotes.ReadRefusedBecause = "Access is denied.";
        Assert.Single(scene.Service.Search(Request()).Hits);

        // Its mail can leave this PC again, so it is asked each time.
        scene.World.Servers[Alice]["Older"] = 7;
        Assert.Equal("notAllHereYet", Refused(scene.Service).Refusal.Reason);
        Assert.Equal(2, scene.World.ServersAsked);
    }

    /// <summary>From the restart, not from the change, to the end of the third day. Then the note goes, and no answer says it.</summary>
    [Fact]
    public void ForThreeDaysFromTheRestart_EveryAnswerSaysThatOlderMailMayStillBeMissing()
    {
        using Scene scene = new();
        scene.Fix(words: Words);
        scene.World.Now += TimeSpan.FromDays(5);
        Assert.Equal("outlookNotRestarted", Refused(scene.Service).Refusal.Reason);
        scene.World.RestartOutlook();
        Assert.Equal(StillFetching, scene.StillComing());

        // thread rests on the same mailboxes.
        Assert.Contains(StillFetching, scene.Service.Thread(ThreadAnswerOrRefusalTests.Talk, null, null).Advice!);

        // Another restart in those days does not start them again.
        scene.World.Now += TimeSpan.FromDays(2);
        scene.World.RestartOutlook();
        Assert.Equal(StillFetching, scene.StillComing());
        scene.World.Now += TimeSpan.FromDays(1) - TimeSpan.FromTicks(1);
        Assert.Equal(StillFetching, scene.StillComing());
        Assert.Single(scene.World.PeriodNotes.Notes);

        scene.World.Now += TimeSpan.FromTicks(1);
        Assert.Null(scene.StillComing());
        Assert.Empty(scene.World.PeriodNotes.Notes);
    }

    /// <summary>Every look notes a period that is too short, so a change the user makes in Outlook is known as well.</summary>
    [Fact]
    public void AChangeByHand_WaitsForTheRestartToo_AndSaysTheSameAfterIt()
    {
        using Scene scene = new();
        Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);

        scene.SetByHand(0);
        Assert.Equal("outlookNotRestarted", Refused(scene.Service).Refusal.Reason);

        scene.World.RestartOutlook();
        Assert.Equal(new[] { "invoice one" }, Subjects(scene.Service.Search(Request())));
        Assert.Equal(StillFetching, scene.StillComing());

        // Made shorter again, it is a mailbox that is kept in part, and all of it begins anew.
        scene.SetByHand(3);
        Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);
        scene.SetByHand(0);
        Assert.Equal("outlookNotRestarted", Refused(scene.Service).Refusal.Reason);
    }

    /// <summary>
    /// The Outlook that runs can be a new one and still older than the change: it waits for a restart nobody can see. So the days
    /// do not run from its start, which would end them before they began.
    /// </summary>
    [Fact]
    public void AChangeByHandUnderAnOutlookThatHasRunForDays_IsSpokenOfAsWell()
    {
        using Scene scene = new();
        Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);
        scene.World.RestartOutlook();
        scene.World.Now += TimeSpan.FromDays(4);
        scene.SetByHand(0);

        Assert.Equal(StillFetching, scene.StillComing());
        scene.World.Now += TimeSpan.FromDays(3) - TimeSpan.FromTicks(1);
        Assert.Equal(StillFetching, scene.StillComing());
        scene.World.Now += TimeSpan.FromTicks(1);
        Assert.Null(scene.StillComing());
    }

    /// <summary>
    /// A new PC: the account keeps everything from its first day, so no check ever saw it shorter, and whenever the first download
    /// pauses both sides hold the same mails. The age of the data file says it, for the shared mailboxes in that file too.
    /// </summary>
    [Fact]
    public void AnAccountThatHasAlwaysKeptEverything_IsSpokenOfWhileItsDataFileIsNew_AndNothingIsNotedOfIt()
    {
        using Scene scene = new(months: 0);
        Mailbox sales = scene.World.Shared("Sales", "AA20", scene.Account);
        sales.Holding(scene.World, "Inbox", 2);
        Assert.Equal(new[] { "invoice one" }, Subjects(scene.Service.Search(Request())));
        Assert.Null(scene.StillComing());

        List<string> asked = new();
        scene.World.DataFileMade = file =>
        {
            asked.Add(file);
            return Noon;
        };
        Assert.Equal(StillFetching, scene.StillComing());
        Assert.Equal(StillFetching.Replace(Alice, "Sales", StringComparison.Ordinal), scene.StillComing(sales));
        Assert.Equal(@"C:\Data\alice@example.com.ost", Assert.Single(asked.Distinct()));
        scene.World.Now += TimeSpan.FromDays(3) - TimeSpan.FromTicks(1);
        Assert.Equal(StillFetching, scene.StillComing());

        scene.World.Now += TimeSpan.FromTicks(1);
        Assert.Null(scene.StillComing());
        Assert.Empty(scene.World.PeriodNotes.Notes);
    }

    /// <summary>The age of the file adds a sentence and never takes an answer away: where it does not read there is none.</summary>
    [Fact]
    public void ADataFileWhoseAgeIsNotKnown_IsNotCalledNew()
    {
        using Scene scene = new(months: 0);
        scene.World.DataFileMade = _ => throw new UnauthorizedAccessException("Access is denied.");
        Assert.Null(scene.StillComing());

        OfflinePeriodHistory history = new(new OfflinePeriodNotesInMemory(), Array.Empty<ProcessStamp>, Noon, _ => Noon);
        Assert.Equal((false, false, true), (history.IsNew(null), history.IsNew(" "), history.IsNew(@"C:\Data\new.ost")));
    }

    /// <summary>
    /// The user leaves a mailbox out whose first mail is still to come. At the first pause of the download it looks complete, and
    /// between two pauses it would make every search over everything refuse, with no way to leave it out again.
    /// </summary>
    [Fact]
    public void AMailboxLeftOutDuringItsFirstDownload_StaysOutUntilItsOlderMailIsHere_OrTheUserTakesItBack()
    {
        using Scene scene = new(months: 0);
        PutArchive(scene.World);
        LeftOutInMemory leftOut = new(scene.Account);
        scene.Service.LeftOut = leftOut;
        scene.World.DataFileMade = _ => Noon.AddHours(-1);

        SearchOutcome answer = scene.Service.Search(Request());
        Assert.Equal(new[] { "invoice of the archive" }, Subjects(answer));
        Assert.Equal(Alice, Assert.Single(answer.NotSearched!).Store);
        SearchRefusedException alone = Refused(scene.Service, Request(scene.Account.Id));
        Assert.Equal("leftOut", alone.Refusal.Reason);
        Assert.Contains("Not all its mail can be searched yet. It takes part again by itself as soon as all its mail can be searched.", alone.Message, StringComparison.Ordinal);

        // The user can have it sooner, and is told what may be missing.
        LeftOutMailbox mark = Assert.Single(leftOut.Marks);
        Assert.Equal("done", scene.Service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.LeaveMailboxOut, StoreId = scene.Account.Id, Undo = true }).Status);
        Assert.Equal(StillFetching, scene.StillComing());

        leftOut.LeaveOut(mark);
        scene.World.Now += TimeSpan.FromDays(3);
        answer = scene.Service.Search(Request());
        Assert.Equal(new[] { "invoice of the archive", "invoice one" }, Subjects(answer).Order(StringComparer.Ordinal));
        Assert.Null(answer.NotSearched);
        Assert.Empty(leftOut.Marks);
    }

    private static void PutArchive(SearchWorld world) =>
        world.PutIndexed(world.DataFile("Archive").Holding(world, "Inbox", 2), "invoice of the archive", Noon.AddDays(-3));

    /// <summary>A shared mailbox can become whole by its own setting, while the account that opened it keeps a year.</summary>
    [Fact]
    public void ASharedMailboxThatBecomesWholeByItsOwnSetting_WaitsForTheRestart_AndThenSaysTheSame()
    {
        using Scene scene = new();
        Mailbox sales = scene.World.Shared("Sales", "AA20", scene.Account);
        sales.Holding(scene.World, "Inbox", 2);
        Assert.Equal("keptOnlyPartly", Refused(scene.Service, Request(sales.Id)).Refusal.Reason);

        scene.SharedKeptWhole = true;
        Assert.Equal("outlookNotRestarted", Refused(scene.Service, Request(sales.Id)).Refusal.Reason);

        scene.World.RestartOutlook();
        Assert.Empty(scene.Service.Search(Request(sales.Id)).Hits);
        Assert.Equal("Outlook may still be fetching older mail of 'Sales', which this search cannot find yet.", scene.StillComing(sales));
        Assert.Equal("keptOnlyPartly", Refused(scene.Service, Request(scene.Account.Id)).Refusal.Reason);
    }

    /// <summary>Without that setting it follows its account, and waits for the same restart.</summary>
    [Fact]
    public void ASharedMailbox_FollowsTheAccountThatWasSet()
    {
        using Scene scene = new();
        Mailbox sales = scene.World.Shared("Sales", "AA20", scene.Account);
        sales.Holding(scene.World, "Inbox", 2);
        Assert.Equal("done", scene.Fix(words: Words).Status);
        Assert.Equal("outlookNotRestarted", Refused(scene.Service, Request(sales.Id)).Refusal.Reason);

        scene.World.RestartOutlook();
        Assert.Empty(scene.Service.Search(Request(sales.Id)).Hits);
        Assert.NotNull(scene.StillComing(sales));

        // A search over everything answers as well, and says it of each.
        SearchOutcome all = scene.Service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(all));
        Assert.Equal(
            new[] { StillFetching, StillFetching.Replace(Alice, "Sales", StringComparison.Ordinal) },
            all.Advice!.Where(a => a.Contains("still be fetching", StringComparison.Ordinal)).Order(StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>What was noted decides whether a mailbox is whole, so where it does not read the mailbox is not called that.</summary>
    [Fact]
    public void WhereTheNotesDoNotRead_TheSearchRefuses()
    {
        using Scene scene = new(months: 0);
        scene.World.PeriodNotes.ReadRefusedBecause = "Access is denied.";
        Assert.Equal("notChecked", Refused(scene.Service).Refusal.Reason);

        scene.World.PeriodNotes.ReadRefusedBecause = null;
        Assert.Single(scene.Service.Search(Request()).Hits);
    }

    [Fact]
    public void AnOutlookThatIsStillClosing_HoldsTheMailboxBack_AndTheDaysRunFromTheLookThatFindsItGone()
    {
        OfflinePeriodNotesInMemory notes = new();
        List<ProcessStamp> outlooks = new() { new ProcessStamp(10, Noon.Ticks) };
        int writes = 0;
        notes.WhenWritten = () => writes++;
        OfflinePeriodPhase Look(bool keepsAll, DateTime now) => new OfflinePeriodHistory(notes, () => outlooks.ToList(), now).Look(Alice, keepsAll);

        Assert.Equal(OfflinePeriodPhase.Settled, Look(false, Noon));
        Assert.Equal(OfflinePeriodPhase.Settled, Look(false, Noon.AddHours(1)));
        Assert.Equal(1, writes);
        Assert.Equal(OfflinePeriodPhase.WaitsForRestart, Look(true, Noon.AddHours(2)));

        outlooks.Add(new ProcessStamp(11, Noon.AddHours(3).Ticks));
        Assert.Equal(OfflinePeriodPhase.WaitsForRestart, Look(true, Noon.AddHours(3)));
        outlooks.RemoveAt(0);
        outlooks.Add(new ProcessStamp(12, Noon.AddHours(4).Ticks));
        Assert.Equal(OfflinePeriodPhase.StillComing, Look(true, Noon.AddHours(5)));
        Assert.Equal(OfflinePeriodPhase.StillComing, Look(true, Noon.AddHours(5).AddDays(3).AddTicks(-1)));
        Assert.Equal(OfflinePeriodPhase.Settled, Look(true, Noon.AddHours(5).AddDays(3)));
        Assert.Empty(notes.Notes);
    }

    /// <summary>A process id is used again: one that started at another moment is another Outlook.</summary>
    [Fact]
    public void AnotherOutlookUnderTheSameProcessId_IsARestart()
    {
        OfflinePeriodNotesInMemory notes = new();
        new OfflinePeriodHistory(notes, () => new[] { new ProcessStamp(10, Noon.Ticks) }, Noon).Note(Alice);
        DateTime restarted = Noon.AddDays(1);
        OfflinePeriodHistory later = new(notes, () => new[] { new ProcessStamp(10, restarted.Ticks) }, restarted);
        Assert.Equal(OfflinePeriodPhase.StillComing, later.Look(Alice, keepsAll: true));
    }

    /// <summary>A search is no place to fail for a note of its own; the repair, which goes by it, does not start without it (below).</summary>
    [Fact]
    public void ANoteThatALookCannotWrite_IsNoReasonToRefuse()
    {
        OfflinePeriodNotesInMemory notes = new() { WriteRefusedBecause = "Access is denied." };
        OfflinePeriodHistory history = new(notes, () => new[] { new ProcessStamp(10, Noon.Ticks) }, Noon);
        Assert.Equal(OfflinePeriodPhase.Settled, history.Look(Alice, keepsAll: false));
        Assert.Throws<UnauthorizedAccessException>(() => history.Note(Alice));
    }

    // ================================================================ which account, which profile, which occasion

    /// <summary>A PC can have several profiles, and Outlook need not run with the one it starts with by itself.</summary>
    [Fact]
    public void TheProfileOutlookRunsWith_IsTheOneThatIsReadAndWritten()
    {
        using Scene scene = new();
        scene.World.RunsWithProfile = "Second profile";
        FakeProfile second = new("Second profile", scene.World.Profile.Registry);
        string section = second.AddAccount(Alice, 12);

        Assert.Equal("done", scene.Fix(words: Words).Status);

        Assert.All(scene.ReadProfiles, name => Assert.Equal("Second profile", name));
        Assert.Equal((0, 0), second.PeriodOf(section));
        Assert.Empty(scene.World.Profile.Writes);
    }

    /// <summary>The same account in two profiles, of which one keeps all its mail: the search goes by the one Outlook runs with.</summary>
    [Theory]
    [InlineData("Home", true)]
    [InlineData("Work", false)]
    public void ASearchGoesByTheProfileOutlookRunsWith(string running, bool keepsAll)
    {
        using Scene scene = new();
        FakeProfile home = new(), work = new();
        home.AddAccount(Alice, 0);
        work.AddAccount(Alice, 12);
        scene.Service.ReadOfflinePeriods = name => new MailboxOfflinePeriods((name == "Home" ? home : work).ReadSections(), null, null, sharedKeptWhole: false);
        scene.World.RunsWithProfile = running;

        if (keepsAll)
        {
            Assert.NotEmpty(scene.Service.Search(Request(scene.Account.Id)).Hits);
        }
        else
        {
            Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);
        }
    }

    [Fact]
    public void WhenOutlookDoesNotSayItsProfile_NothingIsWritten()
    {
        using Scene scene = new();

        // It says it for the look and not for the repair.
        scene.World.PeriodNotes.WhenWritten = () => scene.World.RunsWithProfile = null;
        SearchFixRefusedException refused = scene.NotSet();
        Assert.Equal("profileUnknown", refused.Reason);
        Assert.StartsWith("Nothing was changed: Outlook did not say which profile it runs with", refused.Message, StringComparison.Ordinal);
        scene.LeavingOutInstead(refused);
        scene.NothingHappened();

        // Nor for the look: how much is kept is not known then.
        Assert.Equal("notChecked", scene.NotSet().Reason);
        scene.NothingHappened();
    }

    /// <summary>The yes was to a change from the period the user was told of, and to one such change.</summary>
    [Fact]
    public void AYes_IsForThePeriodThatWasSetThen_AndForOnce()
    {
        using Scene scene = new();
        SearchFixRequest request = scene.Ask();
        HeldBack(scene.Service, request);
        scene.SetByHand(3);
        HeldBack(scene.Service, request);
        scene.NothingHappened();

        Assert.Equal("done", scene.Service.FixSearch(request).Status);
        scene.SetByHand(3);
        HeldBack(scene.Service, request);
        Assert.Single(scene.World.Profile.Writes);
    }

    [Fact]
    public void AnotherAccountIsNotTouched()
    {
        using Scene scene = new();
        string bob = scene.World.Profile.AddAccount("bob@example.com", 3);

        Assert.Equal("done", scene.Fix(words: Words).Status);

        Assert.Equal((3, 0), scene.World.Profile.PeriodOf(bob));
        Assert.Equal((0, 0), scene.World.Profile.PeriodOf(scene.Section));
    }

    // ================================================================ when it does not fit

    [Fact]
    public void WithNothingWrong_OrSomethingElse_ItIsRefused_AndWhatFitsIsNamed()
    {
        using Scene whole = new(months: 0);
        SearchFixRefusedException nothing = whole.NotSet();
        Assert.Equal(SearchFixTexts.NothingToRepair, nothing.Reason);
        Assert.Contains("the index holds every mail of 'alice@example.com'", nothing.Message, StringComparison.Ordinal);
        whole.NothingHappened();

        using Scene behind = new(months: 0);
        behind.World.Put(behind.Account["Inbox"], "Damaged offer", Noon.AddDays(-9));
        behind.World.StaysOut(behind.Service);
        SearchFixRefusedException other = behind.NotSet();
        Assert.Equal("unreadableMails", other.Reason);
        Assert.Equal(SearchFixNames.MoveUnreadableMail, other.Instead!.Arguments["fix"]);
        behind.NothingHappened();
    }

    [Fact]
    public void AMailboxThatIsNotKeptHereAtAll_IsNotHelpedByAPeriod_AndCanBeLeftOutAtOnce()
    {
        using Scene scene = new();
        Mailbox online = scene.World.Add(new Mailbox(new ComStoreDetail("bob@example.com", "AA30", 0, false), null, "bob@example.com", null));
        online.Holding(scene.World, "Inbox", 2);

        SearchFixRefusedException refused = scene.NotSet(of: online);

        Assert.Equal("notKeptOnThisPc", refused.Reason);
        Assert.Contains("Cached Exchange Mode is off for the account", refused.Message, StringComparison.Ordinal);
        Assert.Equal(SearchFixNames.LeaveMailboxOut, refused.Instead!.Arguments["fix"]);
        Assert.False(refused.Instead.Arguments.ContainsKey("other_fix_refused"));
        scene.NothingHappened();
    }

    [Fact]
    public void ASharedMailbox_HasNoPeriodOfItsOwn_SoTheRepairIsNotOffered_AndTheUserIsToldWhichSettingItGoesBy()
    {
        using Scene scene = new();
        Mailbox sales = scene.World.Shared("Sales", "AA20", scene.Account);
        sales.Holding(scene.World, "Inbox", 2);
        const string Setting = "In OutlookAI Settings the user can set 'Keep shared mailboxes fully cached' to On, and then restart Outlook";
        SearchRefusedException search = Refused(scene.Service, Request(sales.Id));
        Assert.Equal(("keptOnlyPartly", null), (search.Refusal.Reason, search.Refusal.Repair));
        Assert.Equal(
            new Dictionary<string, object> { ["fix"] = SearchFixNames.LeaveMailboxOut, ["store_id"] = sales.Id }.OrderBy(a => a.Key),
            search.Refusal.LeaveOut!.Arguments.OrderBy(a => a.Key));
        Assert.Contains(Setting, search.Message, StringComparison.Ordinal);

        SearchFixRefusedException refused = scene.NotSet(of: sales);

        Assert.Equal("keptOnlyPartly", refused.Reason);
        Assert.Contains(Setting, refused.Message, StringComparison.Ordinal);
        Assert.Equal(search.Refusal.LeaveOut.Arguments, refused.Instead!.Arguments);
        scene.NothingHappened();

        // It is left out without a no to a repair that it does not have.
        SearchFixPlan plan = new LeaveMailboxOut(scene.Service).Plan(new SearchFixRequest { Fix = SearchFixNames.LeaveMailboxOut, StoreId = sales.Id });
        Assert.Equal((sales.Id, "keptOnlyPartly|"), (plan.Target, plan.State));
    }

    /// <summary>Where the repair would always refuse, the search does not offer it, and names what a person can do.</summary>
    [Theory]
    [InlineData(3, 700, "keptOnlyPartly", "A policy on this PC sets how much mail Outlook keeps, for every account")]
    [InlineData(null, 500, "headersOnly", "In Outlook, Send/Receive > Download Preferences > Download Full Items changes that.")]
    public void UnderAPolicy_OrWhereOnlyHeadersCome_ItIsNotOffered_AndNotDone(int? policyMonths, int mode, string reason, string says)
    {
        using Scene scene = new(policyMonths: policyMonths, mode: mode);
        SearchRefusedException search = Refused(scene.Service);
        Assert.Equal((reason, null), (search.Refusal.Reason, search.Refusal.Repair));
        Assert.Contains(says, search.Message, StringComparison.Ordinal);
        Assert.Equal(
            new Dictionary<string, object> { ["fix"] = SearchFixNames.LeaveMailboxOut, ["store_id"] = scene.Account.Id }.OrderBy(a => a.Key),
            search.Refusal.LeaveOut!.Arguments.OrderBy(a => a.Key));

        SearchFixRefusedException refused = scene.NotSet();

        Assert.Equal(reason, refused.Reason);
        Assert.Contains(says, refused.Message, StringComparison.Ordinal);
        Assert.Equal(search.Refusal.LeaveOut.Arguments, refused.Instead!.Arguments);
        scene.NothingHappened();
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ")]
    public void WithoutAMailbox_TheCallIsAnArgumentError(string? storeId)
    {
        using Scene scene = new();
        ArgumentException refused = Assert.Throws<ArgumentException>(
            () => scene.Service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.KeepAllMail, StoreId = storeId, UserDirection = Words }));
        Assert.Equal("store_id", refused.ParamName);
    }

    // ================================================================ when Windows does not let it

    [Fact]
    public void WhenTheRestartCannotBeNoted_NothingIsWritten()
    {
        using Scene scene = new();
        scene.World.PeriodNotes.WriteRefusedBecause = "Access is denied.";

        SearchFixRefusedException refused = scene.NotSet();

        Assert.Equal("notNoted", refused.Reason);
        Assert.Contains("(Access is denied)", refused.Message, StringComparison.Ordinal);
        Assert.Contains("By hand: in Outlook, choose File > Account Settings", refused.Message, StringComparison.Ordinal);
        scene.LeavingOutInstead(refused);
        Assert.Equal((12, 0), scene.World.Profile.PeriodOf(scene.Section));
        scene.NothingHappened();
    }

    [Fact]
    public void WhenTheProfileRefusesTheWrite_NothingWasChanged_AndSearchStillOffersIt()
    {
        using Scene scene = new();
        scene.World.Profile.Refused.Add("00036649");

        SearchFixRefusedException refused = scene.NotSet();

        Assert.Equal("notWritten", refused.Reason);
        Assert.Contains("Nothing was changed. By hand: ", refused.Message, StringComparison.Ordinal);
        scene.LeavingOutInstead(refused);
        Assert.Equal((12, 0), scene.World.Profile.PeriodOf(scene.Section));

        // The note alone holds nothing back: the account keeps a year, as before.
        Assert.Equal("keptOnlyPartly", Refused(scene.Service).Refusal.Reason);
        scene.World.Profile.Refused.Clear();
        Assert.Equal("done", scene.Fix(words: Words).Status);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WhenHalfOfItWasWritten_OrItReadsBackOtherwise_TheAnswerSaysSo(bool half)
    {
        using Scene scene = new(months: 12, days: 7);
        scene.World.Profile.RefusedFromWrite = half ? 2 : null;
        scene.World.Profile.Registry.DropsWrites = !half;

        SearchFixOutcome partly = scene.Fix(words: Words);

        Assert.Equal("partly_done", partly.Status);
        Assert.Contains(half ? "could not be put back" : "reads back as 12 instead of 0", partly.Message, StringComparison.Ordinal);
        Assert.Contains("The user should set it in Outlook instead. By hand: in Outlook, choose ", partly.Message, StringComparison.Ordinal);
    }
}
