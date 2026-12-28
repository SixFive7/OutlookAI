using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair that sets an account to keep all its mail (question 260). It writes the account's own offline period and nothing
/// else, and searches go on refusing until Outlook has been restarted, because only then does Outlook read it.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class KeepAllMailTests
{
    private const string Alice = "alice@example.com";
    private const string Words = "Let Outlook keep all my mail, go ahead";

    /// <summary>An Exchange account that keeps a year of its mail, all of which the index holds; the service reads the made-up profile.</summary>
    private sealed class Scene : IDisposable
    {
        internal Scene(int months = 12, int days = 0, int mode = 700, int? policyMonths = null)
        {
            Account = World.Account(Alice, "AA10", "1a2b");
            World.PutIndexed(Account.Holding(World, "Inbox", 3), "invoice one", Noon.AddDays(-2));
            World.Connection = new ComConnectionModes(mode, new[] { new ComAccountConnection(Alice, "AA10", mode) });
            Section = World.Profile.AddAccount(Alice, months, days);
            Service = World.Service();
            Service.ReadOfflinePeriods = () => new MailboxOfflinePeriods(World.Profile.ReadSections(), policyMonths, null, false, World.PeriodChanges.NotTakenOver());
        }

        internal SearchWorld World { get; } = new();

        internal Mailbox Account { get; }

        internal string Section { get; }

        internal MailService Service { get; }

        internal SearchFixOutcome Fix(string? token = null, string? words = null, Mailbox? of = null) =>
            Service.FixSearch(new SearchFixRequest { Fix = SearchFixNames.KeepAllMail, StoreId = (of ?? Account).Id, ConfirmToken = token, UserDirection = words });

        internal SearchFixRefusedException NotSet(string? words = Words, Mailbox? of = null) =>
            Assert.Throws<SearchFixRefusedException>(() => Fix(words: words, of: of));

        /// <summary>The profile is as it was, and no restart of Outlook is waited for.</summary>
        internal void NothingHappened()
        {
            Assert.Empty(World.Profile.Writes);
            Assert.Empty(World.PeriodChanges.Noted);
        }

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
    public void TheLook_SaysWhatTheUserHasToDoAndWhatIsNotKnown_AndWritesNothing()
    {
        using Scene scene = new();
        SearchRefusal refusal = Refused(scene.Service).Refusal;
        Assert.Equal("keptOnlyPartly", refusal.Reason);
        Assert.Equal((SearchFixNames.KeepAllMail, scene.Account.Id), (refusal.Repair!.Arguments["fix"], refusal.Repair.Arguments["store_id"]));

        SearchFixOutcome shown = scene.Fix();

        Assert.Equal("needs_yes", shown.Status);
        Assert.StartsWith("Nothing was changed yet. The account of 'alice@example.com' would be set to keep all its mail on this PC", shown.Message, StringComparison.Ordinal);
        Assert.Contains("The user then has to restart Outlook. Until Outlook has been restarted, searches in this mailbox still refuse.", shown.Message, StringComparison.Ordinal);
        Assert.Contains(KeepAllMail.NotMeasured, shown.Message, StringComparison.Ordinal);
        scene.NothingHappened();
    }

    [Fact]
    public void AfterTheYes_TheAccountIsSetToAll_AndSearchesRefuseUntilOutlookIsRestarted()
    {
        using Scene scene = new();

        // Another server that looks between the two steps must not find a whole mailbox.
        scene.World.PeriodChanges.WhenNoted = () => Assert.Empty(scene.World.Profile.Writes);
        SearchFixOutcome done = scene.Fix(scene.Fix().ConfirmToken);

        Assert.Equal("done", done.Status);
        Assert.StartsWith("The account of 'alice@example.com' is set to keep all its mail on this PC (it was 1 year). The user has to restart Outlook now. ", done.Message, StringComparison.Ordinal);
        Assert.Contains("a search can miss older mail without saying so", done.Message, StringComparison.Ordinal);
        Assert.StartsWith("Do not restart Outlook yourself", Assert.Single(done.Advice!), StringComparison.Ordinal);
        Assert.Equal((0, 0), scene.World.Profile.PeriodOf(scene.Section));
        Assert.Equal(new[] { Alice }, scene.World.PeriodChanges.Noted);

        SearchRefusedException waits = Refused(scene.Service);
        Assert.Equal(("outlookNotRestarted", null, null), (waits.Refusal.Reason, waits.Refusal.Repair, waits.Refusal.LeaveOut));
        Assert.Contains("The user has to restart Outlook.", waits.Message, StringComparison.Ordinal);

        // Once more changes nothing.
        SearchFixRefusedException again = scene.NotSet();
        Assert.Equal("outlookNotRestarted", again.Reason);
        Assert.Contains("The user has to restart Outlook.", again.Message, StringComparison.Ordinal);
        Assert.Null(again.Instead);
        Assert.Equal(2, scene.World.Profile.Writes.Count);

        scene.World.PeriodChanges.OutlookIsRestarted();
        Assert.Equal(new[] { "invoice one" }, Subjects(scene.Service.Search(Request())));
        Assert.Equal(SearchFixTexts.NothingToRepair, scene.NotSet().Reason);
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
        Refused(behind.Service);
        behind.World.Now += DifferenceWatch.AnnouncementTime;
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
        Assert.Equal((sales.Id, "keptOnlyPartly"), (plan.Target, plan.State));
    }

    [Fact]
    public void APolicyThatSetsThePeriod_IsNotWrittenAgainst()
    {
        using Scene scene = new(policyMonths: 3);

        SearchFixRefusedException refused = scene.NotSet();

        Assert.Equal("setByPolicy", refused.Reason);
        Assert.Contains("Whoever manages this PC can change it.", refused.Message, StringComparison.Ordinal);
        scene.LeavingOutInstead(refused);
        scene.NothingHappened();
    }

    [Fact]
    public void WhenOnlyHeadersAreDownloaded_ThatHasToChangeFirst()
    {
        using Scene scene = new(mode: 500);

        SearchFixRefusedException refused = scene.NotSet();

        Assert.Equal("headersOnly", refused.Reason);
        Assert.Contains("or the older mail comes without its text too. In Outlook, Send/Receive > Download Preferences > Download Full Items changes that.", refused.Message, StringComparison.Ordinal);
        scene.LeavingOutInstead(refused);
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
        scene.World.PeriodChanges.RefusedBecause = "Access is denied.";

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
        using Scene scene = new(months: 0, days: 7);
        scene.World.Profile.RefusedFromWrite = half ? 2 : null;
        scene.World.Profile.DropsWrites = !half;

        SearchFixOutcome partly = scene.Fix(words: Words);

        Assert.Equal("partly_done", partly.Status);
        Assert.Contains(half ? "could not be put back either" : "reads back as (0, 7) instead of (0, 0)", partly.Message, StringComparison.Ordinal);
        Assert.Contains("The user should set it in Outlook instead. By hand: in Outlook, choose ", partly.Message, StringComparison.Ordinal);
    }

    // ================================================================ what a change is until Outlook is restarted

    [Fact]
    public void AnAccountThatWaitsForARestart_IsNotWhole_AndTheMailboxesThatFollowItWaitToo()
    {
        FakeProfile profile = new();
        profile.AddAccount(Alice, 0);
        profile.AddAccount("bob@example.com", 0);
        profile.AddAccount("carol@example.com", 12);
        MailboxOfflinePeriods Periods(params string[] noted) => new(profile.ReadSections(), null, null, false, noted);

        MailboxOfflinePeriods noted = Periods("ALICE@example.com");
        Assert.Equal((false, true), (noted.KeepsAllMail(Alice), noted.KeepsAllMail("bob@example.com")));
        Assert.True(noted.WaitsForRestart(new[] { Alice }));
        Assert.True(noted.WaitsForRestart(new[] { Alice, "bob@example.com" }));
        Assert.False(noted.WaitsForRestart(new[] { "bob@example.com" }));

        // Of an account that is not set to All a restart is not all that is wanting.
        Assert.False(noted.WaitsForRestart(new[] { Alice, "carol@example.com" }));
        Assert.False(Periods("carol@example.com").WaitsForRestart(new[] { "carol@example.com" }));

        Assert.True(Periods().KeepsAllMail(Alice));
        Assert.False(Periods().WaitsForRestart(new[] { Alice }));

        // A policy decides for every account, and a change of one of them means nothing under it.
        MailboxOfflinePeriods policy = new(profile.ReadSections(), 0, 0, false, new[] { Alice });
        Assert.Equal((true, true), (policy.SetByPolicy, policy.KeepsAllMail(Alice)));
        Assert.False(policy.WaitsForRestart(new[] { Alice }));
    }
}
