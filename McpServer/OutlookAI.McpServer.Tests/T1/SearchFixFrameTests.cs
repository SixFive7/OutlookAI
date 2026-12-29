using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>fix_search</c> around the repairs (question 260): nothing is changed without the user's yes to what they were shown or
/// their own words beforehand, exactly as <c>send</c> has it, and the audit log says which of the two it was. The repairs here
/// do nothing; the real ones have tests of their own.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchFixFrameTests
{
    private const string UserWords = "Repair the search whenever you need to, do not ask me";

    /// <summary>A repair that notes what it was asked. Its target is its own, so that its lines in the audit log are too.</summary>
    private sealed class Repair : ISearchFix
    {
        internal Repair(string name = SearchFixNames.RestartWindowsSearch) => Name = name;

        public string Name { get; }

        internal string Target { get; } = Guid.NewGuid().ToString("N");

        /// <summary>The state a look finds.</summary>
        internal string State { get; set; } = "one mail";

        internal bool NeedsYes { get; set; } = true;

        internal bool AlwaysAsks { get; set; }

        internal Exception? LookFails { get; set; }

        internal Exception? RepairFails { get; set; }

        internal Action? WhileItRuns { get; set; }

        internal int Looks { get; private set; }

        internal int Applied { get; private set; }

        internal SearchFixRequest? LastRequest { get; private set; }

        internal IReadOnlyList<string> AuditLines => Tests.AuditLines.Of(Target);

        public SearchFixPlan Plan(SearchFixRequest request)
        {
            Looks++;
            LastRequest = request;
            return LookFails == null
                ? new SearchFixPlan { Target = Target, State = State, WhatHappens = "One mail would be moved.", Mails = new[] { new MissingMailView { EntryId = "AA" } }, NeedsYes = NeedsYes, AlwaysAsks = AlwaysAsks }
                : throw LookFails;
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            Applied++;
            Assert.Equal((Target, State), (plan.Target, plan.State));
            WhileItRuns?.Invoke();
            return RepairFails == null
                ? new SearchFixOutcome
                {
                    Fix = Name, Status = "done", Message = "One mail was moved.",
                    Moved = new[] { new SearchFixMovedMail { Id = "BB" }, new SearchFixMovedMail { Id = "CC", Error = "it is locked" } },
                }
                : throw RepairFails;
        }
    }

    private static MailService Over(params Repair[] repairs)
    {
        MailService service = new SearchWorld().Service();
        service.SearchFixes = repairs;
        return service;
    }

    private static SearchFixRequest Ask(Repair repair, string? token = null, string? words = null) =>
        new() { Fix = repair.Name, StoreId = repair.Target, ConfirmToken = token, UserDirection = words };

    private static SearchFixRefusedException Refused(MailService service, SearchFixRequest request) =>
        Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(request));

    /// <summary>The operations in the audit log about this repair, oldest first.</summary>
    private static IEnumerable<string> Audited(Repair repair) => repair.AuditLines.Select(l => Regex.Match(l, " op=(\\S+)").Groups[1].Value);

    /// <summary>A repair waits as a search does. What it saw on the way is no refusal, and the audit log has the one that was given, once.</summary>
    [Fact]
    public void WhatComesByItself_IsWaitedForBeforeARepairRefuses()
    {
        SearchFixRefusedException notYet = new("behind", "Not yet.") { Waits = new[] { SearchWait.ForAChange } };
        Repair repair = new() { LookFails = notYet };
        SearchWorld world = new();
        world.DuringAPause = () => repair.LookFails = world.Pauses.Count == 2 ? null : notYet;
        using MailService service = world.Service();
        service.SearchFixes = new[] { repair };

        Assert.Equal("done", service.FixSearch(Ask(repair, words: UserWords)).Status);
        Assert.Equal((3, 1), (repair.Looks, repair.Applied));
        Assert.DoesNotContain(MailService.FixRefusedOperation, Audited(repair));

        repair.LookFails = notYet;
        Assert.Same(notYet, Refused(service, Ask(repair, words: UserWords)));
        Assert.Equal(1, repair.Applied);
        Assert.Single(Audited(repair), o => o == MailService.FixRefusedOperation);
    }

    // ================================================================ the user's yes

    [Theory]
    [InlineData(null, null)]
    [InlineData("  ", "\t \n")]
    [InlineData(null, "\u200B")]
    public void WithoutACodeAndWithoutWords_NothingIsChanged_AndTheAnswerSaysWhatWouldHappen(string? token, string? words)
    {
        Repair repair = new();
        using MailService service = Over(repair);

        SearchFixOutcome shown = service.FixSearch(Ask(repair, token, words));

        Assert.Equal((repair.Name, "needs_yes"), (shown.Fix, shown.Status));
        Assert.Equal("Nothing was changed yet. One mail would be moved.", shown.Message);
        Assert.StartsWith(UserApproval.CodePrefix, shown.ConfirmToken, StringComparison.Ordinal);
        Assert.Equal("AA", Assert.Single(shown.Mails!).EntryId);
        Assert.Contains("after their yes", Assert.Single(shown.Advice!), StringComparison.OrdinalIgnoreCase);
        Assert.Equal((1, 0), (repair.Looks, repair.Applied));
        Assert.Empty(repair.AuditLines);
    }

    [Fact]
    public void AfterTheYes_TheCodeCarriesItOut_AlsoInAServerThatWasRestarted()
    {
        Repair repair = new();
        string? token;
        using (MailService before = Over(repair))
        {
            token = before.FixSearch(Ask(repair)).ConfirmToken;
        }

        using MailService service = Over(repair);
        SearchFixOutcome done = service.FixSearch(Ask(repair, "  " + token!.ToUpperInvariant() + " "));

        Assert.Equal(("done", 1), (done.Status, repair.Applied));
        Assert.Equal((null, null, null), (done.UserDirection, done.ConfirmTokenIgnored, done.ConfirmToken));
        Assert.Equal(new[] { MailService.FixStartedOperation, MailService.FixOperation }, Audited(repair));
        Assert.All(repair.AuditLines, l => Assert.Contains("fix=\"" + repair.Name + "\" target=\"" + repair.Target + "\" approvedBy=\"confirm_token\"", l, StringComparison.Ordinal));
        Assert.All(repair.AuditLines, l => Assert.DoesNotContain("userDirection=", l, StringComparison.Ordinal));
        Assert.Contains("status=\"done\" moved=\"1\" notMoved=\"1\" result=\"One mail was moved.\"", repair.AuditLines[1], StringComparison.Ordinal);
    }

    [Fact]
    public void ACodeFromBeforeThingsChanged_IsRefused_AndANewLookGivesOneThatFits()
    {
        Repair repair = new();
        using MailService service = Over(repair);
        string? token = service.FixSearch(Ask(repair)).ConfirmToken;

        repair.State = "two mails";
        SearchFixRefusedException refused = Refused(service, Ask(repair, token));
        Assert.Equal("stateChanged", refused.Reason);
        Assert.Contains("Nothing was changed. Call fix_search with the same arguments and without confirm_token", refused.Message, StringComparison.Ordinal);
        Assert.Equal(0, repair.Applied);
        Assert.Equal(MailService.FixRefusedOperation, Assert.Single(Audited(repair)));
        Assert.Contains("reason=\"stateChanged\"", repair.AuditLines[0], StringComparison.Ordinal);

        string? again = service.FixSearch(Ask(repair)).ConfirmToken;
        Assert.NotEqual(token, again);
        Assert.Equal("done", service.FixSearch(Ask(repair, again)).Status);
    }

    [Fact]
    public void ACodeOfSomethingElse_IsRefused()
    {
        Repair repair = new();
        Repair ofAnotherMailbox = new();
        using MailService other = Over(ofAnotherMailbox);
        using MailService service = Over(repair);
        string[] codes =
        {
            other.FixSearch(Ask(ofAnotherMailbox)).ConfirmToken!,
            UserApproval.CodeFor(SearchFixNames.KeepAllMail + "|" + repair.Target, repair.State),
            UserApproval.CodeFor(repair.Target, repair.State),
            "confirm-", "yes",
        };

        foreach (string code in codes)
        {
            SearchFixRefusedException refused = Refused(service, Ask(repair, code));
            Assert.Equal("wrongConfirmToken", refused.Reason);
            Assert.Contains("was not given for this repair. Nothing was changed.", refused.Message, StringComparison.Ordinal);
        }

        Assert.Equal(0, repair.Applied);
        Assert.Equal(codes.Length, Audited(repair).Count(o => o == MailService.FixRefusedOperation));
    }

    /// <summary>The same thing wrong once more is a new occasion: the user said yes to one repair and not to every one like it.</summary>
    [Fact]
    public void ACodeThatCarriedARepairOut_IsUsedUp_AlsoWhenEverythingIsAsItWasAgain()
    {
        Repair repair = new();
        using MailService service = Over(repair);
        string? token = service.FixSearch(Ask(repair)).ConfirmToken;
        Assert.Equal("done", service.FixSearch(Ask(repair, token)).Status);

        Assert.Equal("stateChanged", Refused(service, Ask(repair, token)).Reason);
        Assert.Equal(1, repair.Applied);

        string? again = service.FixSearch(Ask(repair)).ConfirmToken;
        Assert.NotEqual(token, again);
        Assert.Equal("done", service.FixSearch(Ask(repair, again)).Status);
    }

    [Fact]
    public void ARepairThatWasRefusedOnTheWay_DoesNotUseTheYesUp()
    {
        Repair repair = new() { RepairFails = new SearchFixRefusedException("promptRefused", "The prompt was refused.") };
        using MailService service = Over(repair);
        string? token = service.FixSearch(Ask(repair)).ConfirmToken;
        Assert.Equal("promptRefused", Refused(service, Ask(repair, token)).Reason);

        repair.RepairFails = null;
        Assert.Equal("done", service.FixSearch(Ask(repair, token)).Status);
    }

    // ================================================================ the user's words

    [Fact]
    public void WithTheUsersWords_OneCallCarriesItOut_AndTheWordsGoIntoTheAuditLogOnOneLine()
    {
        Repair repair = new();
        using MailService service = Over(repair);

        SearchFixOutcome done = service.FixSearch(Ask(repair, words: "  Repair the search whenever\r\n\tyou need to, do not ask me "));

        Assert.Equal(("done", UserWords), (done.Status, done.UserDirection));
        Assert.Equal((1, 1), (repair.Looks, repair.Applied));
        Assert.Equal(new[] { MailService.FixStartedOperation, MailService.FixOperation }, Audited(repair));
        Assert.All(repair.AuditLines, l => Assert.Contains("approvedBy=\"user_direction\" userDirection=\"" + UserWords + "\"", l, StringComparison.Ordinal));
    }

    [Fact]
    public void WordsThatGoOnAndOn_AreCut()
    {
        Repair repair = new();
        using MailService service = Over(repair);

        string? kept = service.FixSearch(Ask(repair, words: new string('w', 600))).UserDirection;

        Assert.Equal(new string('w', UserApproval.UserDirectionMaxChars - 3) + "...", kept);
        Assert.Contains("userDirection=\"" + kept + "\"", repair.AuditLines[0], StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("fits", "confirm_token+user_direction", null)]
    [InlineData("older", "user_direction", "stateChanged")]
    [InlineData("another", "user_direction", "wrongConfirmToken")]
    public void WithBoth_TheWordsDecide_AndACodeThatDoesNotFitIsSetAsideAndNamed(string code, string approvedBy, string? setAside)
    {
        Repair repair = new();
        using MailService service = Over(repair);
        string? token = code == "another" ? "confirm-of-another" : service.FixSearch(Ask(repair)).ConfirmToken;
        if (code == "older")
        {
            repair.State = "two mails";
        }

        SearchFixOutcome done = service.FixSearch(Ask(repair, token, UserWords));

        Assert.Equal(("done", UserWords, setAside), (done.Status, done.UserDirection, done.ConfirmTokenIgnored));
        Assert.Equal(1, repair.Applied);
        Assert.All(repair.AuditLines, l => Assert.Contains("approvedBy=\"" + approvedBy + "\"", l, StringComparison.Ordinal));
        Assert.All(repair.AuditLines, l => Assert.Equal(setAside != null, l.Contains("confirmTokenIgnored=\"" + setAside + "\"", StringComparison.Ordinal)));
    }

    /// <summary>A repair that reaches further than the words can have meant: they show it, and only the yes to that carries it out.</summary>
    [Fact]
    public void WhereTheWordsAreNotEnough_TheyShowWhatWouldHappen_AndTheCodeCarriesItOut()
    {
        Repair repair = new() { AlwaysAsks = true };
        using MailService service = Over(repair);

        SearchFixOutcome shown = service.FixSearch(Ask(repair, words: UserWords));

        Assert.Equal(("needs_yes", 0), (shown.Status, repair.Applied));
        Assert.Equal(MailService.FixAlwaysAsksAdvice, Assert.Single(shown.Advice!));
        Assert.Contains("also when they told you before to repair without asking", MailService.FixAlwaysAsksAdvice, StringComparison.Ordinal);
        Assert.Empty(repair.AuditLines);

        // Here the words do not stand in for a code that does not fit.
        SearchFixRefusedException refused = Refused(service, Ask(repair, "confirm-of-another", UserWords));
        Assert.Equal(("wrongConfirmToken", 0), (refused.Reason, repair.Applied));
        Assert.Contains("userDirection=\"" + UserWords + "\"", Assert.Single(repair.AuditLines), StringComparison.Ordinal);

        SearchFixOutcome done = service.FixSearch(Ask(repair, shown.ConfirmToken, UserWords));
        Assert.Equal(("done", UserWords), (done.Status, done.UserDirection));
        Assert.All(repair.AuditLines.Skip(1), l => Assert.Contains("approvedBy=\"confirm_token\" userDirection=\"" + UserWords + "\"", l, StringComparison.Ordinal));
        Assert.Equal(3, repair.AuditLines.Count);
    }

    // ================================================================ which repair

    [Fact]
    public void ARepairThatOnlyTakesOneBack_IsDoneWithoutAQuestion()
    {
        Repair repair = new(SearchFixNames.LeaveMailboxOut) { NeedsYes = false };
        using MailService service = Over(repair);

        SearchFixOutcome done = service.FixSearch(new SearchFixRequest { Fix = repair.Name, StoreId = repair.Target, Undo = true });

        Assert.Equal(("done", 1, true), (done.Status, repair.Applied, repair.LastRequest!.Undo));
        Assert.All(repair.AuditLines, l => Assert.Contains("approvedBy=\"not_needed\"", l, StringComparison.Ordinal));
        Assert.Equal(2, repair.AuditLines.Count);
    }

    [Theory]
    [InlineData(SearchFixNames.MoveUnreadableMail)]
    [InlineData(SearchFixNames.RestartWindowsSearch)]
    [InlineData(SearchFixNames.KeepAllMail)]
    public void UndoWithAnotherRepair_IsRefused_BecauseTheRepairWouldBeDoneOnceMore(string name)
    {
        Repair repair = new(name);
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair, words: UserWords);
        request.Undo = true;

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.FixSearch(request));

        Assert.Equal("undo", refused.ParamName);
        Assert.Contains("move_mail", refused.Message, StringComparison.Ordinal);
        Assert.Equal((0, 0), (repair.Looks, repair.Applied));
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ")]
    [InlineData("index_mailbox")]
    [InlineData("restart")]
    public void ANameNoRepairHas_IsRefused_WithTheNamesThereAre(string? name)
    {
        using MailService service = new SearchWorld().Service();

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.FixSearch(new SearchFixRequest { Fix = name, UserDirection = UserWords }));

        Assert.Equal("fix", refused.ParamName);
        string[] names = service.SearchFixes.Select(f => f.Name).ToArray();
        Assert.All(new[] { SearchFixNames.MoveUnreadableMail, SearchFixNames.RestartWindowsSearch, SearchFixNames.KeepAllMail }, n => Assert.Contains(n, names));
        Assert.All(names, n => Assert.Contains(n, refused.Message, StringComparison.Ordinal));
        Assert.DoesNotContain("index_mailbox", refused.Message.Replace("'index_mailbox' is no repair", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Fact]
    public void AName_IsReadWithoutItsCapitalsAndSpaces()
    {
        Repair repair = new();
        using MailService service = Over(new Repair(SearchFixNames.KeepAllMail), repair);

        Assert.Equal(repair.Name, service.FixSearch(new SearchFixRequest { Fix = " Restart_Windows_SEARCH " }).Fix);
        Assert.Equal(1, repair.Looks);
    }

    // ================================================================ when it does not come to it

    [Fact]
    public void ARefusalAtTheLook_IsAuditedOnlyWhenTheCallHadTheUsersYes()
    {
        Repair repair = new() { LookFails = new SearchFixRefusedException("nothingToRepair", "Nothing is wrong.") };
        using MailService service = Over(repair);

        Assert.Equal("nothingToRepair", Refused(service, Ask(repair)).Reason);
        Assert.Empty(repair.AuditLines);

        Assert.Equal("nothingToRepair", Refused(service, Ask(repair, words: UserWords)).Reason);
        string line = Assert.Single(repair.AuditLines);
        Assert.Contains(
            " op=" + MailService.FixRefusedOperation + " fix=\"" + repair.Name + "\" target=\"" + repair.Target + "\" reason=\"nothingToRepair\" userDirection=\"" + UserWords + "\"",
            line, StringComparison.Ordinal);
        Assert.Equal(0, repair.Applied);
    }

    [Fact]
    public void ARepairThatIsRefusedOnTheWay_LeavesBothLines_AndPassesOnWhatToDoInstead()
    {
        SearchFixOffer instead = new(SearchFixNames.LeaveMailboxOut, "store-1", otherFixRefused: true);
        Repair repair = new() { RepairFails = new SearchFixRefusedException("promptRefused", "The prompt was refused.", instead) };
        using MailService service = Over(repair);

        SearchFixRefusedException refused = Refused(service, Ask(repair, words: UserWords));

        Assert.Equal("promptRefused", refused.Reason);
        Assert.Same(instead, refused.Instead);
        Assert.Equal(new[] { MailService.FixStartedOperation, MailService.FixRefusedOperation }, Audited(repair));
    }

    [Fact]
    public void ARepairThatBreaks_IsAuditedAsFailed_AndTheErrorIsNotSwallowed()
    {
        Repair repair = new() { RepairFails = new InvalidOperationException("Outlook went away") };
        using MailService service = Over(repair);

        Assert.Same(repair.RepairFails, Assert.Throws<InvalidOperationException>(() => service.FixSearch(Ask(repair, words: UserWords))));

        Assert.Equal(new[] { MailService.FixStartedOperation, MailService.FixOperation }, Audited(repair));
        Assert.Contains("status=\"failed\" result=\"Outlook went away\"", repair.AuditLines[1], StringComparison.Ordinal);

        // It does not stay the one repair that runs.
        repair.RepairFails = null;
        Assert.Equal("done", service.FixSearch(Ask(repair, words: UserWords)).Status);
    }

    /// <summary>No repair without the line that says who approved it.</summary>
    [Fact]
    public void WhenTheAuditLogCannotBeWritten_NothingIsRepaired()
    {
        Repair repair = new();
        using MailService service = Over(repair);
        string? token = service.FixSearch(Ask(repair)).ConfirmToken;

        using (AuditLines.Lock())
        {
            foreach (SearchFixRequest request in new[] { Ask(repair, token), Ask(repair, words: UserWords) })
            {
                OperationOutcomeException refused = Assert.Throws<OperationOutcomeException>(() => service.FixSearch(request));
                Assert.Equal(MutationOutcome.Unchanged, refused.Outcome);
                Assert.Contains("The repair could not be audit-logged, so it was not started", refused.Message, StringComparison.Ordinal);
            }

            // To look takes no line.
            Assert.Equal("needs_yes", service.FixSearch(Ask(repair)).Status);
        }

        Assert.Equal(0, repair.Applied);
        Assert.Equal("done", service.FixSearch(Ask(repair, token)).Status);
    }

    /// <summary>What was moved stands in the answer and nowhere else, so an audit log that broke down in between does not throw it away.</summary>
    [Fact]
    public void WhenOnlyTheLineAfterwardsCannotBeWritten_TheAnswerIsGivenAndSaysSo()
    {
        FileStream? locked = null;
        Repair repair = new() { WhileItRuns = () => locked = AuditLines.Lock() };
        using MailService service = Over(repair);
        SearchFixOutcome done;
        try
        {
            done = service.FixSearch(Ask(repair, words: UserWords));
        }
        finally
        {
            locked?.Dispose();
        }

        Assert.Equal(("done", 2), (done.Status, done.Moved!.Count));
        Assert.StartsWith("What this repair did could not be written to the audit log: ", Assert.Single(done.Advice!), StringComparison.Ordinal);
        Assert.Equal(new[] { MailService.FixStartedOperation }, Audited(repair));
    }

    [Fact]
    public async Task OneRepairAtATime_WhileALookIsAlwaysAnswered()
    {
        using ManualResetEventSlim started = new();
        using ManualResetEventSlim goOn = new();
        TimeSpan patience = TimeSpan.FromMinutes(1);
        Repair slow = new() { WhileItRuns = () => { started.Set(); Assert.True(goOn.Wait(patience)); } };
        Repair other = new(SearchFixNames.KeepAllMail);
        using MailService service = Over(slow, other);
        Task<SearchFixOutcome> first = Task.Run(() => service.FixSearch(Ask(slow, words: UserWords)));
        try
        {
            Assert.True(started.Wait(patience));
            SearchFixRefusedException refused = Refused(service, Ask(other, words: UserWords));
            Assert.Equal(("fixRunning", 0), (refused.Reason, other.Applied));
            Assert.Equal("needs_yes", service.FixSearch(Ask(other)).Status);
        }
        finally
        {
            goOn.Set();
        }

        Assert.Equal("done", (await first).Status);
        Assert.Equal("done", service.FixSearch(Ask(other, words: UserWords)).Status);
    }
}
