// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What OutlookAI Settings does to the accounts a person already has (<see cref="ExistingAccounts"/>): which they are, what it
/// asks before mail leaves the PC, and what it writes.
/// </summary>
public sealed class ExistingAccountsTests
{
    private const string Ann = "ann@example.com";
    private const string Bob = "bob@example.com";
    private static readonly DateTime Noon = new(2026, 12, 28, 12, 0, 0, DateTimeKind.Utc);
    private static readonly OfflinePeriod Year = OfflinePeriods.At(OfflinePeriods.IndexOf(12, 0));

    private readonly FakeProfileAccountRegistry _registry = new();
    private readonly FakeProfile _work, _home;
    private readonly OfflinePeriodNotesInMemory _notes = new();

    public ExistingAccountsTests()
    {
        _work = new FakeProfile("Work", _registry);
        _home = new FakeProfile("Home", _registry);
    }

    private ExistingAccounts Accounts(string? running = "Work") => new(
        running, _registry, new OfflinePeriodHistory(_notes, () => new[] { new ProcessStamp(10, 77) }, Noon));

    /// <summary>An Exchange account in a profile; returns its section.</summary>
    private string Add(string address, int months, int days = 0, bool shared = true, FakeProfile? profile = null, int flags = 0x184)
    {
        profile ??= _work;
        _registry.Add(profile.Name, 1 + ProfileAccountEntries.ReadAll(_registry).Count, FakeProfileAccountRegistry.Exchange(address));
        return profile.AddAccount(address, months, days, shared ? flags | 0x800 : flags);
    }

    [Fact]
    public void OnlyTheExchangeAccountsOfTheProfileOutlookRunsWith()
    {
        string home = Add(Ann, 12, profile: _home);
        string work = Add(Ann, 3);
        _registry.Add("Work", 8, FakeProfileAccountRegistry.Pop3("pop@example.com"));
        _registry.Add("Work", 9, FakeProfileAccountRegistry.DataFile(Bob));

        ExistingAccount only = Assert.Single(Accounts().Read()!);
        Assert.Equal((Ann, 3), (only.Name, only.Caching!.Months));

        Assert.True(Accounts().Set(OfflinePeriods.All, null).Changed);
        Assert.Equal((0, 0), _work.PeriodOf(work));
        Assert.Equal((12, 0), _home.PeriodOf(home));
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData(" ", false)]
    [InlineData("Work", true)]
    public void WhenTheProfileIsNotKnown_OrDoesNotRead_NothingIsReadOrWritten(string? running, bool refused)
    {
        Add(Ann, 12);
        _registry.RefusesRead = (_, _) => refused ? new UnauthorizedAccessException("denied") : null;

        Assert.Null(Accounts(running).Read());
        ExistingAccountsChange change = Accounts(running).Set(OfflinePeriods.All, true);
        Assert.False(change.Changed);
        Assert.Contains("could not be read", Assert.Single(change.NotDone), StringComparison.Ordinal);
        Assert.Empty(_work.Writes);
        Assert.Empty(_notes.Notes);
    }

    [Fact]
    public void TheWindowSaysWhatEachAccountIsSetTo_AndNothingWhenThereIsNone()
    {
        Add(Ann, 0);
        Add(Bob, 12, shared: false);
        Add("carol@example.com", 0, flags: 0x004);
        _registry.Add("Work", 9, FakeProfileAccountRegistry.Exchange("dan@example.com"));

        Assert.Equal(new[]
        {
            "The Exchange accounts you already have are set to keep on this PC:",
            "ann@example.com: all mail, and shared folders.",
            "bob@example.com: 1 year of mail, no shared folders.",
            "carol@example.com: nothing, because Cached Exchange Mode is off for it in Outlook.",
            "dan@example.com: not known, because its settings could not be read.",
        }, CachedModeSettings.ExistingAccountAdvice(CachedModeSource.UserSetting, Accounts().Read()).Split("\r\n"));
        Assert.Empty(CachedModeSettings.ExistingAccountAdvice(CachedModeSource.UserSetting, Array.Empty<ExistingAccount>()));
    }

    // ===== What leaves the PC is asked first =====

    [Fact]
    public void APeriodShorterThanAnAccountHas_IsAskedFirst_NamingEachAccountThatLosesMailHere()
    {
        Add(Ann, 0);
        Add(Bob, 6);

        string question = ExistingAccounts.QuestionBefore(Accounts().Read()!, Year, null)!;

        Assert.Contains("ann@example.com: mail older than 1 year.", question, StringComparison.Ordinal);
        Assert.DoesNotContain(Bob, question, StringComparison.Ordinal);
        foreach (string said in new[] { "no longer keep this on your PC", "stays on the mail server", "will not search these", "when you restart Outlook", "OutlookAI does not restart it for you" })
        {
            Assert.Contains(said, question, StringComparison.Ordinal);
        }
    }

    /// <summary>What OutlookAI cannot read of an account may be more than was picked, and setting it would take that off this PC.</summary>
    [Fact]
    public void AnAccountWhoseSettingsDoNotRead_IsAskedAboutToo()
    {
        _registry.Add("Work", 9, FakeProfileAccountRegistry.Exchange("dan@example.com"));
        IReadOnlyList<ExistingAccount> accounts = Accounts().Read()!;

        string question = ExistingAccounts.QuestionBefore(accounts, Year, false)!;
        Assert.Contains("dan@example.com: mail older than 1 year.", question, StringComparison.Ordinal);
        Assert.Contains("dan@example.com: the shared folders it opens.", question, StringComparison.Ordinal);
        Assert.Null(ExistingAccounts.QuestionBefore(accounts, OfflinePeriods.All, true));
    }

    /// <summary>
    /// The accounts did not read when the question before the change was due, so nobody was asked. They read again now, and are
    /// left alone all the same.
    /// </summary>
    [Fact]
    public void WhenNobodyCouldBeAsked_NothingIsSet()
    {
        Add(Ann, 0);

        ExistingAccountsChange change = Accounts().Set(null, Year, null);

        Assert.False(change.Changed);
        Assert.Contains("could not be read", Assert.Single(change.NotDone), StringComparison.Ordinal);
        Assert.Empty(_work.Writes);
        Assert.True(Accounts().Set(Accounts().Read(), Year, null).Changed);
    }

    [Theory]
    [InlineData(12, 0, 0, 0, false)] // a year to All
    [InlineData(12, 0, 12, 0, false)] // the same
    [InlineData(0, 14, 1, 0, false)] // two weeks to a month
    [InlineData(0, 0, 60, 0, true)] // All to five years
    [InlineData(1, 0, 0, 14, true)] // a month to two weeks
    [InlineData(18, 0, 24, 0, true)] // not one of Outlook's: asked, because nobody can say
    public void OnlyMailThatLeaves_IsAskedAbout(int months, int days, int toMonths, int toDays, bool asked)
    {
        Add(Ann, months, days);

        Assert.Equal(asked, ExistingAccounts.QuestionBefore(Accounts().Read()!, OfflinePeriods.At(OfflinePeriods.IndexOf(toMonths, toDays)), true) != null);
    }

    [Fact]
    public void TheBoxOff_IsAskedFirst_WhereItIsOn_AndOnIsNot()
    {
        Add(Ann, 0);
        Add(Bob, 0, shared: false);
        Add("carol@example.com", 0, flags: 0x004); // keeps nothing here, so nothing leaves
        IReadOnlyList<ExistingAccount> accounts = Accounts().Read()!;

        string question = ExistingAccounts.QuestionBefore(accounts, null, false)!;
        Assert.Contains("ann@example.com: the shared folders it opens.", question, StringComparison.Ordinal);
        Assert.DoesNotContain(Bob, question, StringComparison.Ordinal);
        Assert.DoesNotContain("carol", question, StringComparison.Ordinal);
        Assert.Null(ExistingAccounts.QuestionBefore(accounts, null, true));
    }

    // ===== What is written =====

    [Fact]
    public void EveryAccountGetsWhatWasPicked_AndNothingElse()
    {
        string ann = Add(Ann, 0);
        string bob = Add(Bob, 3, shared: false);

        ExistingAccountsChange change = Accounts().Set(Year, null);

        Assert.True(change.Changed);
        Assert.Empty(change.NotDone);
        Assert.Equal((12, 0), _work.PeriodOf(ann));
        Assert.Equal((12, 0), _work.PeriodOf(bob));
        Assert.Equal(new[] { true, false }, Accounts().Read()!.Select(a => a.Caching!.SharedFolders!.Value));
        Assert.Empty(_notes.Notes);
    }

    [Fact]
    public void AccountsThatHaveItAlready_OrKeepNothingHere_AreLeftAlone()
    {
        Add(Ann, 0);
        Add("carol@example.com", 12, shared: false, flags: 0x004);
        IReadOnlyList<ExistingAccount> accounts = Accounts().Read()!;

        Assert.False(ExistingAccounts.Differ(accounts, OfflinePeriods.All, true));
        Assert.True(ExistingAccounts.Differ(accounts, Year, null));
        Assert.True(ExistingAccounts.Differ(accounts, null, false));

        ExistingAccountsChange change = Accounts().Set(OfflinePeriods.All, true);
        Assert.False(change.Changed);
        Assert.Empty(change.NotDone);
        Assert.Empty(_work.Writes);
        Assert.Empty(_notes.Notes);
    }

    /// <summary>Until Outlook has restarted and fetched it, a search has to know that this mail is not here yet.</summary>
    [Fact]
    public void MailThatIsStillToCome_IsNoted_BeforeItIsWritten()
    {
        Add(Ann, 12, shared: false);
        var writesSeen = new List<int>();
        _notes.WhenWritten = () => writesSeen.Add(_work.Writes.Count);

        Accounts().Set(OfflinePeriods.All, true);

        Assert.Equal("10@77", _notes.Notes[Ann]);
        Assert.Equal("10@77", _notes.Notes[OfflinePeriodHistory.SharedMailboxes]);
        Assert.Equal(new[] { 0, 0 }, writesSeen);
        Assert.Equal(2, _work.Writes.Count);
    }

    [Fact]
    public void WhenItCannotBeNoted_ThatAccountIsNotChanged()
    {
        Add(Ann, 12);
        _notes.WriteRefusedBecause = "Access is denied.";

        ExistingAccountsChange change = Accounts().Set(OfflinePeriods.All, null);

        Assert.False(change.Changed);
        Assert.Contains("ann@example.com was not changed", Assert.Single(change.NotDone), StringComparison.Ordinal);
        Assert.Empty(_work.Writes);
    }

    [Fact]
    public void AnAccountThatCannotBeWritten_IsNamed_AndTheOthersAreDone()
    {
        _registry.Add("Work", 9, FakeProfileAccountRegistry.Exchange("dan@example.com"));
        string ann = Add(Ann, 0);

        ExistingAccountsChange change = Accounts().Set(Year, null);

        Assert.True(change.Changed);
        Assert.Contains("dan@example.com", Assert.Single(change.NotDone), StringComparison.Ordinal);
        Assert.Equal((12, 0), _work.PeriodOf(ann));
    }
}
