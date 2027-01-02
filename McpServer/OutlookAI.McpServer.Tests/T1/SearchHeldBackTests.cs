// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;

using ModelContextProtocol.Protocol;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;
using static OutlookAI.McpServer.Tests.T1.ThreadAnswerOrRefusalTests;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A mailbox of which mail can be on its server alone (<see cref="MailboxReadiness.IsGap"/>). It is searched by the mail on this PC, which has to
/// be complete in the index as ever. The first asking is held back with what is not here and with a code, and the same one again with that code
/// answers and says it first.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchHeldBackTests
{
    private const int Connected = 700, NotConnected = 400;
    private const string Bob = "bob@example.com", Dave = "dave@example.com";

    /// <summary>What every answer over the mailbox of <see cref="One"/> says first.</summary>
    private const string OfAlice =
        "Outlook is not connected for 'alice@example.com' (newest mail searched: 2026-07-01 12:05 UTC), so mail that came in later is not here and is not searched.";

    private const string OfDave = "Outlook does not say how much of 'dave@example.com' is on this PC, so what is only on the server is not searched.";

    /// <summary>An account whose Inbox holds one hit in the index, which is its newest mail.</summary>
    private static SearchWorld One(out Folder inbox, int mode = NotConnected)
    {
        SearchWorld world = new();
        inbox = world.Account(Alice, "AA10", "1a2b").Holding(world, "Inbox", 3);
        world.PutIndexed(inbox, "invoice one", Noon.AddMinutes(5), conversation: Talk);
        world.Connect(mode);
        return world;
    }

    /// <summary>A second account, which is not connected either.</summary>
    private static Folder AndBob(SearchWorld world)
    {
        Folder inbox = world.Account(Bob, "BB10", "3c4d").Holding(world, "Inbox", 2);
        world.Connect(NotConnected);
        return inbox;
    }

    private static void ConnectOnly(SearchWorld world, string address) => world.Connection = new ComConnectionModes(
        Connected,
        new[] { new ComAccountConnection(Alice, "AA10", address == Alice ? Connected : NotConnected), new ComAccountConnection(Bob, "BB10", address == Bob ? Connected : NotConnected) });

    private static SearchRequest Before(DateTime? moment, int top = 25) => new() { Query = Word, BeforeUtc = moment, Top = top };

    /// <summary>The code of a search that is held back.</summary>
    private static string HeldBack(MailService service, SearchRequest? request = null) => HeldBackAnswer.CodeIn(Refused(service, request).Message);

    private static string HeldBack(Func<ThreadOutcome> thread) => HeldBackAnswer.CodeIn(Assert.Throws<SearchRefusedException>(thread).Message);

    /// <summary>The same search again, with a code.</summary>
    private static SearchRequest With(string? code, SearchRequest? request = null)
    {
        request ??= Request();
        request.HeldBackCode = code;
        return request;
    }

    /// <summary>The answer to a search that is held back first.</summary>
    private static SearchOutcome Again(MailService service, SearchRequest? request = null) => service.Search(With(HeldBack(service, request), request));

    // ==================================================================== held back once, then answered

    [Theory]
    [InlineData(100)]
    [InlineData(200)]
    [InlineData(300)]
    [InlineData(400)]
    public void ASearch_IsHeldBackWithWhatIsNotHere_AndTheSameOneWithItsCodeAnswersAndSaysItFirst(int mode)
    {
        SearchWorld world = One(out Folder inbox, mode);
        using MailService service = world.Service();

        SearchRefusedException held = Refused(service);
        string code = HeldBackAnswer.CodeIn(held.Message);
        Assert.Equal(
            "Held back once, and the call is valid: " + OfAlice + " That does not change by waiting: the PC needs a connection, and \"Work Offline\" in Outlook's "
            + "Send/Receive tab has to be off. The answer will be without that mail. If you meant it, send the same call again with this code in 'held_back_code', "
            + "and it will go through: " + code,
            held.Message);
        Assert.Equal(("notConnected", Alice, inbox.Mailbox.Id), (held.Refusal.Reason, held.Refusal.Store, held.Refusal.StoreId));
        Assert.Equal(("nothing", null, null), (WaitsFor(held.Refusal), held.Refusal.LeaveOut, held.Refusal.Repair));

        SearchOutcome answer = service.Search(With(code));
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Equal((OfAlice, null), (answer.NotOnThisPc, answer.Advice));
        Assert.StartsWith("{\"notOnThisPc\":\"Outlook is not connected for", JsonSerializer.Serialize(answer, OutlookTools.Json), StringComparison.Ordinal);

        world.Connect(Connected);
        answer = service.Search(Request());
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Null(answer.NotOnThisPc);
    }

    /// <summary>An agent reads it as every other refusal of a search: an error, with the reason and the mailbox beside it.</summary>
    [Fact]
    public async Task HeldBack_IsARefusalLikeAnyOther_AndNamesNoTimeToWait()
    {
        using MailService service = One(out _).Service();
        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => service.Search(Request()));

        Assert.True(result.IsError);
        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        JsonElement error = parsed.RootElement.GetProperty("error");
        Assert.Equal(("SearchRefused", "notConnected", "unchanged"), (error.GetProperty("type").GetString(), error.GetProperty("reason").GetString(), error.GetProperty("outcome").GetString()));
        Assert.False(error.TryGetProperty("retryAfterSeconds", out _));
        JsonElement refused = parsed.RootElement.GetProperty("refused");
        Assert.Equal(("notConnected", Alice), (refused.GetProperty("reason").GetString(), refused.GetProperty("store").GetString()));
    }

    [Fact]
    public void SeveralSearchesAtOnce_AreEachHeldBack_AndEachRepeatIsAnswered()
    {
        SearchWorld world = One(out Folder inbox);
        using MailService service = world.Service();
        SearchRequest[] three = { Request(), Request(folderId: inbox.Id), new() { Query = Word, From = "carol" } };
        foreach (SearchRequest request in three)
        {
            request.HeldBackCode = HeldBack(service, request);
        }

        Assert.All(new[] { three[1], three[2], three[0] }, request => Assert.StartsWith("Outlook is not connected", service.Search(request).NotOnThisPc, StringComparison.Ordinal));
    }

    [Fact]
    public void WithoutItsCode_OrWithAnother_TheSameSearchIsHeldBackAgain_InTheSameWordsWithTheSameCode()
    {
        using MailService service = One(out Folder inbox).Service();
        string held = Refused(service).Message;
        string ofAnotherSearch = HeldBack(service, Request(folderId: inbox.Id));
        Assert.All(new[] { null, string.Empty, "abc", ofAnotherSearch }, code => Assert.Equal(held, Refused(service, With(code)).Message));

        Assert.NotNull(service.Search(With("  " + HeldBackAnswer.CodeIn(held) + "\n")).NotOnThisPc);
    }

    [Fact]
    public void AnAnswerUsesTheCodeUp_SoTheSameSearchLaterIsHeldBackAgainWithAnother()
    {
        using MailService service = One(out _).Service();
        string code = HeldBack(service);
        service.Search(With(code));
        string next = HeldBack(service, With(code));
        Assert.NotEqual(code, next);
        Assert.NotNull(service.Search(With(next)).NotOnThisPc);
    }

    /// <summary>The first of two is still at work when the second comes, so that one finds the code taken.</summary>
    [Fact]
    public void OfTwoRepeatsSideBySide_OneIsAnswered_AndTheOtherHeldBack()
    {
        SearchWorld world = One(out Folder inbox);
        Folder projects = LacksAMail(world, inbox.Mailbox);
        using MailService service = world.Service();
        string code = HeldBack(service);
        string? second = null;
        world.DuringAPause = () =>
        {
            second = HeldBack(service, With(code));
            world.Index(projects, projects.InOutlook[^1]);
        };

        Assert.NotNull(service.Search(With(code)).NotOnThisPc);
        Assert.Equal(code, second);

        // Gone through once: the other one is a new asking by now.
        Assert.NotEqual(code, HeldBack(service, With(code)));
    }

    /// <summary>An app that gave up on a slow repeat sends it again, with the code it has.</summary>
    [Fact]
    public void ARepeatNobodyWaitsForAnyMore_LeavesItsCodeToTheNextOne()
    {
        SearchWorld world = One(out Folder inbox);
        Folder projects = LacksAMail(world, inbox.Mailbox);
        using MailService service = world.Service();
        string code = HeldBack(service);

        using CancellationTokenSource gaveUp = new();
        service.RequestToken = () => gaveUp.Token;
        world.DuringAPause = () =>
        {
            gaveUp.Cancel();
            world.Index(projects, projects.InOutlook[^1]);
        };
        Assert.Throws<OperationCanceledException>(() => service.Search(With(code)));

        service.RequestToken = () => CancellationToken.None;
        Assert.NotNull(service.Search(With(code)).NotOnThisPc);
    }

    /// <summary>A larger top or an earlier before asks for more of what was answered. The same again, or less, is a new asking.</summary>
    [Fact]
    public void ASearchThatGoesOnWhereTheAnswerEnded_IsNotHeldBack()
    {
        using MailService service = One(out _).Service();
        Again(service);
        Assert.Equal(OfAlice, service.Search(Request(top: 100)).NotOnThisPc);
        string code = HeldBack(service, Request(top: 100));

        // Held back with one top, and answered with whichever.
        Assert.NotNull(service.Search(With(code)).NotOnThisPc);

        Assert.NotNull(service.Search(Before(Noon.AddDays(-1))).NotOnThisPc);
        Assert.NotNull(service.Search(Before(Noon.AddDays(-2))).NotOnThisPc);
        HeldBack(service, Before(Noon.AddDays(-2)));
        HeldBack(service, Before(Noon.AddDays(-1)));
        HeldBack(service, Before(null));
    }

    /// <summary>
    /// What stops an answer for another reason does not count as having been told. What the search waits for comes after the telling: nobody waits for
    /// an answer that is held back then (<see cref="ASearchThatIsHeldBack_IsThatBeforeItWaits"/>).
    /// </summary>
    [Fact]
    public void ARefusalForAnotherReason_UsesNothingUp()
    {
        SearchWorld world = One(out Folder inbox);
        using MailService service = world.Service();
        string code = HeldBack(service);

        Mail late = LacksAMail(world, inbox.Mailbox).InOutlook[^1];
        Assert.Equal("behind", Refused(service, With(code)).Refusal.Reason);
        Assert.Equal("behind", Refused(service, With(code, Request(top: 3))).Refusal.Reason);
        world.Index(inbox.Mailbox["Projects"], late);
        Assert.NotNull(service.Search(With(code)).NotOnThisPc);

        // The other way round: refused for what nothing waits for first, then held back like any.
        world.InWindowsSearchScope = _ => false;
        SearchRequest other = Request(storeId: inbox.Mailbox.Id);
        Assert.Equal("leftOutOfWindowsSearch", Refused(service, other).Refusal.Reason);
        world.InWindowsSearchScope = _ => true;
        Assert.NotNull(Again(service, other).NotOnThisPc);
    }

    /// <summary>The caller is not made to wait for being told, and its repeat waits for what the index lacks and is answered in one call.</summary>
    [Fact]
    public void ASearchThatIsHeldBack_IsThatBeforeItWaits()
    {
        SearchWorld world = One(out Folder inbox);
        Folder projects = LacksAMail(world, inbox.Mailbox);
        world.DuringAPause = () => world.Index(projects, projects.InOutlook[^1]);
        using MailService service = world.Service();

        string code = HeldBack(service);
        Assert.Empty(world.Pauses);
        Assert.Equal(OfAlice, service.Search(With(code)).NotOnThisPc);
        Assert.Single(world.Pauses);

        // Answered, so the same search later is a new asking, and is told anew before anything is waited for.
        projects.InIndex.RemoveAt(0);
        HeldBack(service);
        Assert.Single(world.Pauses);
    }

    /// <summary>The same of a mailbox whose server holds more. Its server is asked at each look, so the answer has the number of its own moment.</summary>
    [Fact]
    public void WhileMailIsOnTheServerAlone_TheSearchIsHeldBackBeforeItWaits_AndTheRepeatCountsAnewAtEachLook()
    {
        SearchWorld world = One(out Folder inbox, Connected);
        Folder projects = LacksAMail(world, inbox.Mailbox);
        world.Servers[Alice] = new() { ["Inbox"] = inbox.InOutlook.Count + 5, ["Projects"] = projects.InOutlook.Count };
        world.DuringAPause = () =>
        {
            world.Index(projects, projects.InOutlook[^1]);
            world.Servers[Alice]["Inbox"] = inbox.InOutlook.Count + 3;
        };
        using MailService service = world.Service();

        SearchRefusedException held = Refused(service);
        Assert.Equal("notAllHereYet", held.Refusal.Reason);
        Assert.Equal((0, 1), (world.Pauses.Count, world.ServersAsked));

        Assert.Equal(
            "Mail that is on the server and not on this PC is not searched: 3 mails of 'alice@example.com', in 'Inbox'.",
            service.Search(With(HeldBackAnswer.CodeIn(held.Message))).NotOnThisPc);
        Assert.Equal((1, 3), (world.Pauses.Count, world.ServersAsked));
    }

    private const string NotCheckedOfAlice = "Not checked: whether all mail of 'alice@example.com' is on this PC, because the server did not say how much it holds.";

    /// <summary>A number that did not come makes nothing better that is known to be missing.</summary>
    [Fact]
    public void WhatIsKnownToBeMissing_IsSaid_AlsoWhenTheServerLeavesTheNumberOfAnotherFolderOut()
    {
        SearchWorld world = One(out Folder inbox, Connected);
        inbox.Mailbox.Holding(world, "Projects", 3);
        world.Servers[Alice] = new() { ["Inbox"] = inbox.InOutlook.Count + 6, ["Projects"] = NotSaid };
        using MailService service = world.Service();

        SearchRefusedException held = Refused(service);
        Assert.Equal("notAllHereYet", held.Refusal.Reason);
        SearchOutcome answer = service.Search(With(HeldBackAnswer.CodeIn(held.Message)));
        Assert.Equal("Mail that is on the server and not on this PC is not searched: 6 mails of 'alice@example.com', in 'Inbox'.", answer.NotOnThisPc);
        Assert.Equal(NotCheckedOfAlice, Assert.Single(answer.Advice!));
    }

    [Fact]
    public void AFolderTheServerAloneHas_OfWhichItSaysNoNumber_IsNotTakenForAnEmptyOne()
    {
        SearchWorld world = One(out Folder inbox, Connected);
        world.Servers[Alice] = new() { ["Inbox"] = inbox.InOutlook.Count, ["Older"] = NotSaid };
        using MailService service = world.Service();

        for (int asked = 1; asked <= 2; asked++)
        {
            Assert.Equal(NotCheckedOfAlice, Assert.Single(service.Search(Request()).Advice!));
            Assert.Equal(asked, world.ServersAsked);
        }

        world.Servers[Alice]["Older"] = 0;
        Assert.Null(service.Search(Request()).Advice);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConnectedInBetween_AndLostAgain_IsHeldBackAgain(bool answeredBefore)
    {
        SearchWorld world = One(out _);
        using MailService service = world.Service();
        string code = HeldBack(service);
        if (answeredBefore)
        {
            service.Search(With(code));
        }

        // Whoever looks: any check of the mailbox sees it.
        world.Connect(Connected);
        service.CheckSearch();
        world.Connect(NotConnected);
        Assert.NotEqual(code, HeldBack(service, With(code, Request(top: 100))));
    }

    /// <summary>A mode that says nothing is not a connection.</summary>
    [Fact]
    public void AConnectionThatDidNotReadInBetween_IsNoConnection()
    {
        SearchWorld world = One(out _);
        using MailService service = world.Service();
        string code = HeldBack(service);
        world.Connect(0);
        Assert.Equal("notChecked", Refused(service, With(code)).Refusal.Reason);
        world.Connect(NotConnected);
        Assert.NotNull(service.Search(With(code)).NotOnThisPc);
    }

    [Fact]
    public void AnotherServer_IsAnotherChat_AndIsHeldBackForItself()
    {
        SearchWorld world = One(out _);
        using MailService one = world.Service();
        using MailService other = world.Service();
        string ofOne = HeldBack(one);
        string ofTheOther = HeldBack(other, With(ofOne));
        Assert.NotNull(one.Search(With(ofOne)).NotOnThisPc);
        Assert.NotNull(other.Search(With(ofTheOther)).NotOnThisPc);
    }

    // ==================================================================== until when

    [Fact]
    public void AMailThatIsNotInTheIndexYet_IsFound_AndIsTheNewest()
    {
        SearchWorld world = One(out Folder inbox);
        world.Put(inbox, "invoice two", Noon.AddMinutes(9));
        using MailService service = world.Service();

        SearchOutcome answer = Again(service);
        Assert.Equal(new[] { "invoice two", "invoice one" }, Subjects(answer));
        Assert.Equal(OfAlice.Replace("12:05", "12:09", StringComparison.Ordinal), answer.NotOnThisPc);
    }

    /// <summary>
    /// A rule can have filed the newest mail where the check of new mail does not look. What Outlook wrote in its own logs when it lost
    /// its server is no mail that came in, and neither is a draft or a mail that bears a date to come.
    /// </summary>
    [Fact]
    public void TheNewestMail_IsTheOneInAnyFolderSearched_AndNoLogAndNoDraftAndNoMailWithADateToCome()
    {
        SearchWorld world = One(out Folder inbox);
        Mailbox alice = inbox.Mailbox;
        world.PutIndexed(alice.Holding(world, "Projects", 1), "an offer", Noon.AddMinutes(30));
        world.PutIndexed(alice.Holding(world, "Sync Issues", 0, isSyncIssues: true), "Synchronization Log", Noon.AddHours(3));
        world.Put(alice.Holding(world, "Drafts", 0), "a draft", Noon.AddHours(2));
        world.PutIndexed(inbox, "from the future", DateTime.UtcNow.AddYears(2));
        world.PutIndexed(alice.Holding(world, "Archive", 0), "an older offer", Noon.AddDays(-20));
        using MailService service = world.Service();
        Assert.Equal(OfAlice.Replace("12:05", "12:30", StringComparison.Ordinal), Again(service).NotOnThisPc);

        // Of one folder it is that folder's.
        Assert.Contains("(newest mail searched: 2026-06-11 12:00 UTC)", Again(service, Request(folderId: alice["Archive"].Id)).NotOnThisPc, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderWithoutAMail_LeavesTheMomentOut()
    {
        SearchWorld world = One(out Folder inbox);
        inbox.Mailbox.Holding(world, "Archive", 0);
        using MailService service = world.Service();

        SearchOutcome answer = Again(service, Request(folderId: inbox.Mailbox["Archive"].Id));
        Assert.Empty(answer.Hits);
        Assert.Equal("Outlook is not connected for 'alice@example.com', so mail that came in later is not here and is not searched.", answer.NotOnThisPc);
    }

    // ==================================================================== several mailboxes

    [Fact]
    public void SeveralMailboxes_AreOneRefusalWithOneCode_AndOneSentence_AndOneThatIsConnectedIsNotInIt()
    {
        SearchWorld world = One(out _);
        world.PutIndexed(AndBob(world), "a mail to Bob", Noon.AddMinutes(-90));
        world.DataFile(Archive).Holding(world, "Inbox", 3);
        using MailService service = world.Service();

        const string Both = "Outlook is not connected for 'alice@example.com' (newest mail searched: 2026-07-01 12:05 UTC) and 'bob@example.com' (newest mail "
            + "searched: 2026-07-01 10:30 UTC), so mail that came in later is not here and is not searched.";
        string held = Refused(service).Message;
        Assert.Contains(Both, held, StringComparison.Ordinal);
        Assert.Equal(Both, service.Search(With(HeldBackAnswer.CodeIn(held))).NotOnThisPc);

        ConnectOnly(world, Bob);
        Assert.Equal(OfAlice, Again(service).NotOnThisPc);
    }

    /// <summary>The repeat goes through for what the caller was told of, and for no more than that.</summary>
    [Fact]
    public void AMailboxThatIsLostBeforeTheRepeat_IsToldOfToo_WithACodeOfItsOwn()
    {
        SearchWorld world = One(out _);
        AndBob(world);
        ConnectOnly(world, Bob);
        using MailService service = world.Service();
        string code = HeldBack(service);

        world.Connect(NotConnected);
        SearchRefusedException held = Refused(service, With(code));
        Assert.Contains("'alice@example.com' (", held.Message, StringComparison.Ordinal);
        Assert.Contains("'bob@example.com' (", held.Message, StringComparison.Ordinal);

        // The code of the first warning says nothing of the second mailbox.
        string ofBoth = HeldBackAnswer.CodeIn(held.Message);
        Assert.NotEqual(code, ofBoth);

        // One of the two that comes back is no reason to ask again.
        ConnectOnly(world, Bob);
        Assert.Equal(OfAlice, service.Search(With(ofBoth)).NotOnThisPc);
    }

    [Fact]
    public void ASearchInAMailboxThatIsConnected_SaysNothing()
    {
        SearchWorld world = One(out _);
        Mailbox archive = world.DataFile(Archive);
        world.PutIndexed(archive.Holding(world, "Inbox", 1), "invoice of the archive");
        using MailService service = world.Service();
        Assert.Null(service.Search(Request(storeId: archive.Id)).NotOnThisPc);
    }

    [Fact]
    public void OfManyMailboxes_ThreeAreNamed_AndTheOthersCounted()
    {
        MailboxToJudge[] five = Enumerable.Range(1, 5).Select(i => new MailboxToJudge { Name = "box " + i, Gaps = new[] { MailboxObstacle.NotConnected } }).ToArray();
        List<string> looked = new();
        DateTime? Newest(MailboxToJudge mailbox)
        {
            looked.Add(mailbox.Name);
            return mailbox == five[1] ? null : Noon.AddMinutes(looked.Count);
        }

        Assert.Equal(
            "Outlook is not connected for 'box 1' (newest mail searched: 2026-07-01 12:01 UTC), 'box 2', 'box 3' (newest mail searched: 2026-07-01 12:03 UTC) and "
            + "2 more, so mail that came in later is not here and is not searched.",
            SearchRefusalTexts.NotOnThisPc(five, "searched", Newest));

        // The index is asked for no mailbox that is not named.
        Assert.Equal(new[] { "box 1", "box 2", "box 3" }, looked);
    }

    // ==================================================================== IMAP and Outlook.com

    /// <summary>An IMAP account whose Inbox holds one hit in the index.</summary>
    private static Folder AndDave(SearchWorld world)
    {
        Folder inbox = world.Imap(Dave).Holding(world, "Inbox", 3);
        world.PutIndexed(inbox, "invoice of Dave", Noon.AddMinutes(-30), conversation: Talk);
        return inbox;
    }

    [Fact]
    public void AnImapMailbox_IsHeldBackOnce_AndIsNotOfferedToBeLeftOut()
    {
        SearchWorld world = new();
        Folder inbox = AndDave(world);
        using MailService service = world.Service();

        SearchRefusedException held = Refused(service);
        string code = HeldBackAnswer.CodeIn(held.Message);
        Assert.Equal(
            "Held back once, and the call is valid: " + OfDave + " Of an IMAP or Outlook.com mailbox Outlook keeps as much here as the account's setting \"Mail to keep "
            + "offline\" says, and OutlookAI cannot read that setting. The answer will be without that mail. If you meant it, send the same call again with this "
            + "code in 'held_back_code', and it will go through: " + code,
            held.Message);
        Assert.Equal(("syncedWithItsServer", Dave, inbox.Mailbox.Id), (held.Refusal.Reason, held.Refusal.Store, held.Refusal.StoreId));
        Assert.Equal(("nothing", null, null), (WaitsFor(held.Refusal), held.Refusal.LeaveOut, held.Refusal.Repair));

        // Nothing closes that gap, so nothing in between makes the repeat a new search.
        service.CheckSearch();
        SearchOutcome answer = service.Search(With(code));
        Assert.Equal(new[] { "invoice of Dave" }, Subjects(answer));
        Assert.Equal((OfDave, null), (answer.NotOnThisPc, answer.Advice));
        code = HeldBack(service);

        // The mail that is here has to be in the index as ever.
        LacksAMail(world, inbox.Mailbox);
        Assert.Equal("behind", Refused(service, With(code)).Refusal.Reason);
    }

    /// <summary>A connection that is lost says nothing of the mailbox beside it, and the other way round.</summary>
    [Fact]
    public void AnImapMailboxBesideOneThatIsNotConnected_IsOneRefusal_AndTwoSentences()
    {
        SearchWorld world = One(out _);
        AndDave(world);
        using MailService service = world.Service();

        SearchRefusedException held = Refused(service);
        Assert.StartsWith("Held back once, and the call is valid: " + OfAlice + " " + OfDave + " That does not change by waiting: ", held.Message, StringComparison.Ordinal);
        Assert.Contains(" Of an IMAP or Outlook.com mailbox Outlook keeps as much here ", held.Message, StringComparison.Ordinal);
        Assert.Equal(("notConnected", Alice), (held.Refusal.Reason, held.Refusal.Store));
        SearchOutcome answer = service.Search(With(HeldBackAnswer.CodeIn(held.Message)));
        Assert.Equal(new[] { "invoice one", "invoice of Dave" }, Subjects(answer));
        Assert.Equal(OfAlice + " " + OfDave, answer.NotOnThisPc);

        string code = HeldBack(() => service.Thread(Talk, null, null));
        Assert.Equal(OfAlice + " " + OfDave, service.Thread(Talk, null, null, heldBackCode: code).NotOnThisPc);

        world.Connect(Connected);
        Assert.Equal(OfDave, Again(service).NotOnThisPc);
    }

    /// <summary>The user said yes to leaving it out while a search refused for it.</summary>
    [Fact]
    public void AnImapMailboxThatWasLeftOut_ComesBackByItself()
    {
        SearchWorld world = new();
        Folder inbox = AndDave(world);
        LeftOutInMemory leftOut = new();
        leftOut.LeaveOut(new LeftOutMailbox { StoreEntryId = inbox.Mailbox.StoreEntryId, Name = Dave, Reason = "syncedWithItsServer", SinceUtc = Noon.AddDays(-3) });
        using MailService service = world.Service(leftOut);

        SearchOutcome answer = Again(service);
        Assert.Equal(new[] { "invoice of Dave" }, Subjects(answer));
        Assert.Equal((OfDave, SearchRefusalTexts.BackInSearches(Dave), null), (answer.NotOnThisPc, answer.Advice!.Single(), answer.NotSearched));
        Assert.Empty(leftOut.Marks);
    }

    // ==================================================================== whatever else is wrong still refuses

    [Fact]
    public void AMailTheIndexLacks_RefusesAsEver()
    {
        SearchWorld world = One(out Folder inbox);
        LacksAMail(world, inbox.Mailbox);
        using MailService service = world.Service();
        SearchRequest repeat = With(HeldBack(service));
        Assert.Equal("behind", Refused(service, repeat).Refusal.Reason);

        world.StaysOut(service, repeat);
        Assert.Equal("unreadableMails", Refused(service, repeat).Refusal.Reason);
    }

    [Theory]
    [InlineData("kept in part", "keptOnlyPartly")]
    [InlineData("left out of Windows Search", "leftOutOfWindowsSearch")]
    [InlineData("without a mail", "noMailHereYet")]
    [InlineData("only headers come", "headersOnly")]
    [InlineData("nothing says whether it is connected", "notChecked")]
    public void EveryOtherObstacle_RefusesAsEver_HoweverOften(string wrong, string reason)
    {
        SearchWorld world = One(out Folder inbox);
        switch (wrong)
        {
            case "kept in part": world.Periods = new MailboxOfflinePeriods(Array.Empty<ProfileRegistryEntry>(), 12, 0, false); break;
            case "left out of Windows Search": world.InWindowsSearchScope = _ => false; break;
            case "without a mail": inbox.InOutlook.Clear(); break;
            case "only headers come": world.Connect(500); break;
            default: world.Connect(0); break;
        }

        using MailService service = world.Service();
        Assert.Equal(reason, Refused(service).Refusal.Reason);
        Assert.Equal(reason, Refused(service).Refusal.Reason);
    }

    // ==================================================================== thread, a mailbox left out, outlook_health

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Thread_DoesTheSame_AlsoWhereOutlookItselfGaveTheConversation(bool outlookHasToAnswer)
    {
        SearchWorld world = One(out Folder inbox);
        Folder bob = AndBob(world);
        world.PutIndexed(bob, "RE: invoice one", Noon.AddMinutes(6), conversation: Talk);
        if (outlookHasToAnswer)
        {
            LacksAMail(world, inbox.Mailbox);
        }

        using MailService service = world.Service();
        string asked = inbox.InOutlook[^1].EntryId;
        SearchRefusedException held = Assert.Throws<SearchRefusedException>(() => service.Thread(null, asked, null));
        Assert.StartsWith("Held back once, and the call is valid: Outlook is not connected for 'alice@example.com' (", held.Message, StringComparison.Ordinal);
        string code = HeldBackAnswer.CodeIn(held.Message);
        Assert.Equal(code, HeldBack(() => service.Thread(null, asked, null)));

        ThreadOutcome outcome = service.Thread(null, asked, null, heldBackCode: code);
        Assert.Equal(new[] { "invoice one", "RE: invoice one" }, outcome.Hits.Select(h => h.Subject));
        Assert.Contains(" and 'bob@example.com' (newest mail searched: 2026-07-01 12:06 UTC), so ", outcome.NotOnThisPc, StringComparison.Ordinal);
        Assert.Null(outcome.Advice);
        Assert.StartsWith("{\"notOnThisPc\":\"", JsonSerializer.Serialize(outcome, OutlookTools.Json), StringComparison.Ordinal);

        // More of the same conversation is no new asking, and the same again is.
        Assert.NotNull(service.Thread(null, asked, null, 200).NotOnThisPc);
        Assert.NotEqual(code, HeldBack(() => service.Thread(null, asked, null, 200, code)));

        world.Connect(Connected);
        Assert.Null(service.Thread(null, asked, null).NotOnThisPc);
    }

    /// <summary>A mail is the same one by the short id of a hit and by its own.</summary>
    [Fact]
    public void Thread_KnowsAMailByEitherOfItsIds_AndSharesNothingWithSearch()
    {
        SearchWorld world = One(out Folder inbox);
        Mail second = world.Put(inbox, "RE: invoice one", Noon.AddMinutes(9), conversation: Talk);
        using MailService service = world.Service();
        string hit = Again(service).Hits.Single(h => h.Subject == second.Subject).Id;
        Assert.NotEqual(second.EntryId, hit);

        string code = HeldBack(() => service.Thread(null, hit, null));
        Assert.Equal(2, service.Thread(null, second.EntryId, null, heldBackCode: code).Hits.Count);

        // Another mail, another mailbox to look in, or the conversation by its own id is another asking.
        Assert.Throws<SearchRefusedException>(() => service.Thread(null, inbox.InOutlook[^2].EntryId, null));
        Assert.Throws<SearchRefusedException>(() => service.Thread(null, hit, inbox.Mailbox.Id));
        Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, null, null));
    }

    /// <summary>
    /// A mailbox that was left out takes part again, also while Outlook is not connected. Not one of which only the headers came: Outlook
    /// says that while it is connected and not otherwise, and the user would be asked again for what they had said yes to.
    /// </summary>
    [Theory]
    [InlineData("noMailHereYet", true)]
    [InlineData("headersOnly", false)]
    public void AMailboxLeftOut_ComesBackWithTheAnswer_ButNotOneOfWhichOnlyTheHeadersCame(string leftOutFor, bool comesBack)
    {
        SearchWorld world = One(out Folder inbox);
        world.PutIndexed(world.DataFile(Archive).Holding(world, "Inbox", 1), "invoice of the archive", Noon.AddDays(-2));
        LeftOutInMemory leftOut = new();
        leftOut.LeaveOut(new LeftOutMailbox { StoreEntryId = inbox.Mailbox.StoreEntryId, Name = Alice, Reason = leftOutFor, SinceUtc = Noon.AddDays(-3) });
        using MailService service = world.Service(leftOut);
        string? code = null;
        if (comesBack)
        {
            // A search that is held back answers nothing, so the answer after it still has to say who is back.
            code = HeldBack(service);
            Assert.Single(leftOut.Marks);
        }

        SearchOutcome answer = service.Search(With(code));
        Assert.Equal(comesBack ? new[] { "invoice one", "invoice of the archive" } : new[] { "invoice of the archive" }, Subjects(answer));
        Assert.Equal((comesBack ? OfAlice : null, comesBack ? SearchRefusalTexts.BackInSearches(Alice) : null), (answer.NotOnThisPc, answer.Advice?.Single()));
        Assert.Equal(comesBack ? null : leftOutFor, answer.NotSearched?.Single().Reason);
        Assert.Equal(comesBack ? 0 : 1, leftOut.Marks.Count);

        // Connected again and whole, it comes back as any other.
        world.Connect(Connected);
        Assert.Equal(new[] { "invoice one", "invoice of the archive" }, Subjects(service.Search(Request())));
        Assert.Empty(leftOut.Marks);
    }

    /// <summary>
    /// Its verdict is what a search does with the mailbox, so it is that of the mail that is here, and the connection stands beside it. It holds
    /// nothing back and counts for no search.
    /// </summary>
    [Fact]
    public void OutlookHealth_ComparesWhatIsHere_AndSaysThatOutlookIsNotConnected()
    {
        SearchWorld world = One(out Folder inbox);
        world.DataFile(Archive).Holding(world, "Inbox", 3);
        using MailService service = world.Service();

        SearchCheckView check = service.CheckSearch();
        Assert.Equal(("complete", "complete"), (check.Verdict, check.Mailboxes![0].Verdict));
        Assert.Null(check.Mailboxes[0].Obstacles);
        Assert.Equal((MailboxReadiness.Describe(MailboxObstacle.NotConnected, Alice), null), (check.Mailboxes[0].NotEstablished, check.Mailboxes[1].NotEstablished));
        const string Said = " Outlook is not connected for 'alice@example.com', so mail that came in later is not here and is not counted.";
        Assert.EndsWith(Said, check.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("from the server", check.Message, StringComparison.Ordinal);
        HeldBack(service);

        // Whatever the numbers say.
        LacksAMail(world, inbox.Mailbox);
        check = service.CheckSearch();
        Assert.Equal("behind", check.Verdict);
        Assert.EndsWith(Said, check.Message, StringComparison.Ordinal);
    }

    // ==================================================================== what makes a search the same one

    /// <summary>Whatever says what is looked for makes another search of it. A parameter that comes to it has to be thought of here.</summary>
    [Fact]
    public void EveryParameter_MakesAnotherSearch_ButTheThreeThatSayHowFarAnAnswerGoes_AndTheCode()
    {
        string[] theSame = { nameof(SearchRequest.Top), nameof(SearchRequest.SnippetChars), nameof(SearchRequest.BeforeUtc), nameof(SearchRequest.HeldBackCode) };
        string plain = MailService.SameSearch(new SearchRequest());
        foreach (PropertyInfo parameter in typeof(SearchRequest).GetProperties())
        {
            SearchRequest request = new();
            Type type = Nullable.GetUnderlyingType(parameter.PropertyType) ?? parameter.PropertyType;
            parameter.SetValue(request, type switch
            {
                _ when type == typeof(string) => "x",
                _ when type == typeof(DateTime) => Noon,
                _ when type == typeof(int) => 7,
                _ when type == typeof(bool) => !((bool?)parameter.GetValue(request) ?? false),
                _ => Enum.GetValues(type).Cast<object>().First(v => !v.Equals(parameter.GetValue(request))),
            });
            Assert.True(theSame.Contains(parameter.Name) == (plain == MailService.SameSearch(request)), parameter.Name);
        }
    }

    [Fact]
    public void TwoSearches_NeverRunIntoOne_AndSpacesAroundTheWordsAreNoDifference()
    {
        static string Of(string? query, string? from) => MailService.SameSearch(new SearchRequest { Query = query, From = from });
        string[] all = { Of("ab", null), Of("a", "b"), Of(null, "ab"), Of("a1:b", null), Of("\"a b\"", null), Of("a b", null), Of("-1", null), Of(null, null) };
        Assert.Equal(all.Length, all.Distinct().Count());
        Assert.Equal(Of("a b", null), Of(" a b ", string.Empty));
    }

    /// <summary>One that goes further back is the same search only after an answer, so of several sent at once each is held back.</summary>
    [Fact]
    public void SearchesThatDifferInBeforeAlone_AreEachHeldBack_AndEachRepeatIsAnswered()
    {
        using MailService service = One(out _).Service();
        SearchRequest[] three = { Before(Noon), Before(Noon.AddDays(-30)), Before(null) };
        foreach (SearchRequest request in three)
        {
            request.HeldBackCode = HeldBack(service, request);
        }

        // The repeats, the earliest first: the later ones are no step back from it, and go through as what they are.
        Assert.All(new[] { three[1], three[0], three[2] }, request => Assert.NotNull(service.Search(request).NotOnThisPc));
        HeldBack(service, Before(null));
    }
}
