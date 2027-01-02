// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.RepairAsks;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>fix_search</c> around the repairs: a repair is held back once and says what it would do, the same call sent again does
/// it, the user's own words do it at once, and the audit log says which of the two it was. The repairs here do nothing; the
/// real ones have tests of their own.
/// </summary>
public sealed class SearchFixFrameTests
{
    private const string UserWords = "Repair the search whenever you need to, do not ask me";

    /// <summary>A repair that notes what it was asked. Its target is its own, so that its lines in the audit log are too.</summary>
    private sealed class Repair : ISearchFix
    {
        internal Repair(string name = SearchFixNames.KeepAllMail) => Name = name;

        public string Name { get; }

        internal string Target { get; set; } = Guid.NewGuid().ToString("N");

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
                ? new SearchFixPlan { Target = Target, State = State, WhatHappens = "One mail would be moved.", NeedsYes = NeedsYes, AlwaysAsks = AlwaysAsks }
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
                    Moved = new[] { new SearchFixMovedMail { Id = "BB", HasMoved = true }, new SearchFixMovedMail { Id = "CC", Error = "it is locked" } },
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

    private static SearchFixRequest Ask(Repair repair, string? words = null) =>
        new()
        {
            Fix = repair.Name,
            StoreId = repair.Name is SearchFixNames.KeepAllMail or SearchFixNames.LeaveMailboxOut ? repair.Target : null,
            FolderId = repair.Name == SearchFixNames.MoveUnreadableMail ? repair.Target : null,
            UserDirection = words,
        };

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

    // ================================================================ held back once

    [Theory]
    [InlineData(null)]
    [InlineData("\t \n")]
    [InlineData("\u200B")]
    public void ARepair_IsHeldBackOnce_AndTheSameCallWithItsCodeCarriesItOut(string? words)
    {
        Repair repair = new();
        using MailService service = Over(repair);

        HeldBackException held = Assert.Throws<HeldBackException>(() => service.FixSearch(Ask(repair, words)));

        Assert.Equal(
            "Held back once, and the call is valid: nothing was changed yet, because a repair of the search is the user's to decide. One mail would be moved. "
            + "Tell the user this and ask whether to do it, unless they already asked for it. If you meant it, send the same call again with this code in "
            + "'held_back_code', and it will go through: " + HeldBackAnswer.CodeIn(held.Message),
            held.Message);
        Assert.Equal(MutationOutcome.Unchanged, held.Outcome);
        Assert.Equal((1, 0), (repair.Looks, repair.Applied));
        string line = Assert.Single(repair.AuditLines);
        Assert.Contains(" op=" + MailService.FixHeldBackOperation + " fix=\"" + repair.Name + "\" target=\"" + repair.Target + "\" pid=", line, StringComparison.Ordinal);

        SearchFixRequest repeat = Ask(repair, words);
        repeat.HeldBackCode = HeldBackAnswer.CodeIn(held.Message);
        SearchFixOutcome done = service.FixSearch(repeat);

        Assert.Equal(("done", null, 1), (done.Status, done.UserDirection, repair.Applied));
        Assert.Equal(new[] { MailService.FixHeldBackOperation, MailService.FixStartedOperation, MailService.FixOperation }, Audited(repair));
        Assert.All(repair.AuditLines.Skip(1), l => Assert.Contains("fix=\"" + repair.Name + "\" target=\"" + repair.Target + "\" approvedBy=\"held_back_code\"", l, StringComparison.Ordinal));
        Assert.All(repair.AuditLines, l => Assert.DoesNotContain("userDirection=", l, StringComparison.Ordinal));
        Assert.Contains("status=\"done\" moved=\"1\" notMoved=\"1\" result=\"One mail was moved.\"", repair.AuditLines[2], StringComparison.Ordinal);
    }

    /// <summary>However often it comes: only the code says that the warning was read.</summary>
    [Fact]
    public void TheSameCallWithoutTheCode_OrWithAnother_IsHeldBackAgainInTheSameWords()
    {
        Repair repair = new();
        using MailService service = Over(repair);
        string held = Assert.Throws<HeldBackException>(() => service.FixSearch(Ask(repair))).Message;

        SearchFixRequest wrong = Ask(repair);
        wrong.HeldBackCode = new string('0', 32);
        Assert.All(new[] { Ask(repair), wrong, Ask(repair) }, again => Assert.Equal(held, Assert.Throws<HeldBackException>(() => service.FixSearch(again)).Message));
        Assert.Equal(0, repair.Applied);
    }

    [Fact]
    public async Task OfTwoRepeatsSideBySide_OneIsCarriedOut_AndTheOtherIsHeldBack()
    {
        using ManualResetEventSlim started = new();
        using ManualResetEventSlim goOn = new();
        TimeSpan patience = TimeSpan.FromMinutes(1);
        Repair repair = new() { WhileItRuns = () => { started.Set(); Assert.True(goOn.Wait(patience)); } };
        using MailService service = Over(repair);
        SearchFixRequest repeat = Ask(repair);
        HeldBack(service, repeat);

        Task<SearchFixOutcome> first = Task.Run(() => service.FixSearch(repeat));
        try
        {
            Assert.True(started.Wait(patience));
            Assert.Equal(repeat.HeldBackCode, HeldBackAnswer.CodeIn(Assert.Throws<HeldBackException>(() => service.FixSearch(repeat)).Message));
        }
        finally
        {
            goOn.Set();
        }

        Assert.Equal(("done", 1), ((await first).Status, repair.Applied));
    }

    /// <summary>What the repair finds is part of the call: the user was told of one mail and not of two.</summary>
    [Fact]
    public void WhenWhatItFindsHasChanged_ItIsHeldBackAnew()
    {
        Repair repair = new();
        using MailService service = Over(repair);
        SearchFixRequest one = Ask(repair), two = Ask(repair);
        HeldBack(service, one);

        repair.State = "two mails";
        two.HeldBackCode = one.HeldBackCode;
        HeldBack(service, two);
        Assert.NotEqual(one.HeldBackCode, two.HeldBackCode);
        Assert.Equal(0, repair.Applied);
        Assert.Equal("done", service.FixSearch(two).Status);

        // The first was told and never carried out, and is remembered.
        repair.State = "one mail";
        Assert.Equal("done", service.FixSearch(one).Status);
    }

    [Fact]
    public void AnotherRepairOrAnotherMailbox_IsAnotherCall()
    {
        Repair repair = new();
        Repair another = new(SearchFixNames.LeaveMailboxOut) { Target = repair.Target };
        using MailService service = Over(repair, another);
        SearchFixRequest first = Ask(repair);
        HeldBack(service, first);

        HeldBack(service, Ask(another));
        string mailbox = repair.Target;
        repair.Target = Guid.NewGuid().ToString("N");
        HeldBack(service, Ask(repair));
        Assert.Equal((0, 0), (repair.Applied, another.Applied));

        repair.Target = mailbox;
        Assert.Equal("done", service.FixSearch(first).Status);
        Assert.Equal(0, another.Applied);
    }

    /// <summary>The same thing wrong once more is a new occasion: the user said yes to one repair and not to every one like it.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData(UserWords)]
    public void OnceItWentThrough_TheSameCallIsHeldBackAnew_AlsoWhenEverythingIsAsItWasAgain(string? words)
    {
        Repair repair = new();
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair);
        HeldBack(service, request);
        request.UserDirection = words;
        Assert.Equal("done", service.FixSearch(request).Status);

        // The code of the first time is used up, also where the user's words had it done without.
        request.UserDirection = null;
        string usedUp = request.HeldBackCode!;
        HeldBack(service, request);
        Assert.NotEqual(usedUp, request.HeldBackCode);
        Assert.Equal(1, repair.Applied);
        Assert.Equal("done", service.FixSearch(request).Status);
    }

    /// <summary>A repeat that comes to nothing for another reason was asked about already, and its code lets the next one through.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ARepairThatFailedOnTheWay_IsNotHeldBackAgain(bool refused)
    {
        Repair repair = new() { RepairFails = refused ? new SearchFixRefusedException("promptRefused", "The prompt was refused.") : new InvalidOperationException("Outlook went away") };
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair);
        HeldBack(service, request);
        Assert.Same(repair.RepairFails, Assert.ThrowsAny<Exception>(() => service.FixSearch(request)));

        repair.RepairFails = null;
        Assert.Equal("done", service.FixSearch(request).Status);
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

        Assert.Equal(new string('w', SendApproval.UserDirectionMaxChars - 3) + "...", kept);
        Assert.Contains("userDirection=\"" + kept + "\"", repair.AuditLines[0], StringComparison.Ordinal);
    }

    /// <summary>A repair that reaches further than the words can have meant: they do not carry it out at once, and the same call with its code does.</summary>
    [Fact]
    public void WhereTheWordsAreNotEnough_ItIsHeldBackOnceAllTheSame()
    {
        Repair repair = new() { AlwaysAsks = true };
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair, words: UserWords);

        Assert.Equal("One mail would be moved. " + MailService.FixAskAllTheSame, HeldBack(service, request));

        Assert.Contains("also when they told you before to repair without asking", MailService.FixAskAllTheSame, StringComparison.Ordinal);
        Assert.Equal(0, repair.Applied);
        string line = Assert.Single(repair.AuditLines);
        Assert.Contains(" op=" + MailService.FixHeldBackOperation + " ", line, StringComparison.Ordinal);
        Assert.Contains(" userDirection=\"" + UserWords + "\"", line, StringComparison.Ordinal);

        SearchFixOutcome done = service.FixSearch(request);

        Assert.Equal(("done", UserWords), (done.Status, done.UserDirection));
        Assert.All(repair.AuditLines.Skip(1), l => Assert.Contains("approvedBy=\"held_back_code\" userDirection=\"" + UserWords + "\"", l, StringComparison.Ordinal));
        Assert.Equal(3, repair.AuditLines.Count);
    }

    /// <summary>The words only say why, so the call is the same one with them and without.</summary>
    [Fact]
    public void TheWords_AreNoPartOfTheCall()
    {
        Repair repair = new() { AlwaysAsks = true };
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair, words: UserWords);
        HeldBack(service, request);

        request.UserDirection = null;
        Assert.Equal("done", service.FixSearch(request).Status);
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

    /// <summary>A mailbox beside a folder can be another one than the folder's, and a repair that passes it over says nothing of that.</summary>
    [Theory]
    [InlineData(SearchFixNames.MoveUnreadableMail, "store_id", "takes folder_id and no store_id")]
    [InlineData(SearchFixNames.KeepAllMail, "folder_id", "takes store_id and no folder_id")]
    [InlineData(SearchFixNames.LeaveMailboxOut, "folder_id", "takes store_id and no folder_id")]
    [InlineData(SearchFixNames.RestartWindowsSearch, "folder_id", "takes neither folder_id nor store_id")]
    [InlineData(SearchFixNames.RestartWindowsSearch, "store_id", "takes neither folder_id nor store_id")]
    public void AnArgumentTheRepairDoesNotLookAt_IsRefused(string name, string argument, string says)
    {
        Repair repair = new(name);
        using MailService service = Over(repair);
        SearchFixRequest request = Ask(repair, words: UserWords);
        request.StoreId = argument == "store_id" ? "another" : request.StoreId;
        request.FolderId = argument == "folder_id" ? "another" : request.FolderId;

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.FixSearch(request));

        Assert.Equal(argument, refused.ParamName);
        Assert.Contains(name + " " + says + ". Nothing was changed.", refused.Message, StringComparison.Ordinal);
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
        Repair repair = new(SearchFixNames.RestartWindowsSearch);
        using MailService service = Over(new Repair(), repair);

        SearchFixRequest request = new() { Fix = " Restart_Windows_SEARCH " };
        HeldBack(service, request);
        request.Fix = "restart_windows_search";
        Assert.Equal(repair.Name, service.FixSearch(request).Fix);
        Assert.Equal((2, 1), (repair.Looks, repair.Applied));
    }

    // ================================================================ when it does not come to it

    [Fact]
    public void ARefusalAtTheLook_IsAudited_WithTheUsersWordsWhereThereWereAny()
    {
        Repair repair = new() { LookFails = new SearchFixRefusedException("nothingToRepair", "Nothing is wrong.") };
        using MailService service = Over(repair);

        Assert.Equal("nothingToRepair", Refused(service, Ask(repair)).Reason);
        Assert.Equal("nothingToRepair", Refused(service, Ask(repair, words: UserWords)).Reason);

        string line = " op=" + MailService.FixRefusedOperation + " fix=\"" + repair.Name + "\" target=\"" + repair.Target + "\" reason=\"nothingToRepair\"";
        Assert.Equal(2, repair.AuditLines.Count);
        Assert.Contains(line + " pid=", repair.AuditLines[0], StringComparison.Ordinal);
        Assert.Contains(line + " userDirection=\"" + UserWords + "\" pid=", repair.AuditLines[1], StringComparison.Ordinal);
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
        Repair other = new(SearchFixNames.LeaveMailboxOut);
        service.SearchFixes = new[] { repair, other };
        SearchFixRequest repeat = Ask(repair);
        HeldBack(service, repeat);

        using (AuditLines.Lock())
        {
            foreach (SearchFixRequest request in new[] { repeat, Ask(repair, words: UserWords) })
            {
                OperationOutcomeException refused = Assert.Throws<OperationOutcomeException>(() => service.FixSearch(request));
                Assert.Equal(MutationOutcome.Unchanged, refused.Outcome);
                Assert.Contains("The repair could not be audit-logged, so it was not started", refused.Message, StringComparison.Ordinal);
            }

            // What changes nothing is answered all the same.
            HeldBack(service, Ask(other));
        }

        Assert.Equal(0, repair.Applied);
        Assert.Equal("done", service.FixSearch(repeat).Status);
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
    public async Task OneRepairAtATime_WhileACallIsHeldBackAllTheSame()
    {
        using ManualResetEventSlim started = new();
        using ManualResetEventSlim goOn = new();
        TimeSpan patience = TimeSpan.FromMinutes(1);
        Repair slow = new() { WhileItRuns = () => { started.Set(); Assert.True(goOn.Wait(patience)); } };
        Repair other = new(SearchFixNames.LeaveMailboxOut);
        using MailService service = Over(slow, other);
        SearchFixRequest request = Ask(other);
        Task<SearchFixOutcome> first = Task.Run(() => service.FixSearch(Ask(slow, words: UserWords)));
        try
        {
            Assert.True(started.Wait(patience));
            SearchFixRefusedException refused = Refused(service, Ask(other, words: UserWords));
            Assert.Equal(("fixRunning", 0), (refused.Reason, other.Applied));
            HeldBack(service, request);
            Assert.Equal("fixRunning", Refused(service, request).Reason);
        }
        finally
        {
            goOn.Set();
        }

        // Refused for another reason, it has its code still.
        Assert.Equal("done", (await first).Status);
        Assert.Equal("done", service.FixSearch(request).Status);
    }
}
