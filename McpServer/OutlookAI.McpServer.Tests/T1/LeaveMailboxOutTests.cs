// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;
using static OutlookAI.McpServer.Tests.RepairAsks;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The repair <c>leave_mailbox_out</c>: it looks at the mailbox itself, at that moment, leaves out only one that neither time
/// nor another repair helps, and takes it back. Everything that can be wrong with a mailbox, over a
/// <see cref="SearchWorld"/>; and what list_accounts and outlook_health say of a mailbox that is left out.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class LeaveMailboxOutTests
{
    private const string Name = "Archive";
    private const string Address = "bob@example.com";

    /// <summary>
    /// A profile with a data file that is in order and the mailbox the test is about, which holds five mails and has
    /// <paramref name="wrong"/>. What needs a second look has had its first one.
    /// </summary>
    private static MailService Scene(string wrong, out SearchWorld world, out Mailbox mailbox)
    {
        world = new SearchWorld();
        world.PutIndexed(world.DataFile("Mail").Holding(world, "Inbox", 3), "invoice in order", Noon.AddDays(-2));
        switch (wrong)
        {
            case "not in the index":
                mailbox = Holding(world, world.DataFile(Name, indexed: false));
                break;
            case "not in the index, Windows Search works":
                mailbox = Holding(world, world.DataFile(Name, indexed: false));
                world.Windows = Working();
                break;
            case "not in the index, Windows Search is paused":
                mailbox = Holding(world, world.DataFile(Name, indexed: false));
                world.Windows = Paused();
                break;
            case "indexed where it was before":
                mailbox = Holding(world, world.DataFile(Name, indexedFrom: @"C:\Old\Archive.pst"));
                break;
            case "indexed where it was before, Windows Search works":
                mailbox = Holding(world, world.DataFile(Name, indexedFrom: @"C:\Old\Archive.pst"));
                world.Windows = Working();
                break;
            case "Windows Search is told to leave it out":
                mailbox = Holding(world, world.DataFile(Name));
                world.InWindowsSearchScope = url => !url.Contains(Name, StringComparison.Ordinal);
                break;
            case "Windows Search is told to leave it out, and has dropped it":
                mailbox = Holding(world, world.DataFile(Name, indexed: false));
                world.InWindowsSearchScope = url => !url.Contains("/" + Name + "($", StringComparison.Ordinal);
                break;
            case "nothing says whether Windows Search is to take it in":
                mailbox = Holding(world, world.DataFile(Name));
                world.InWindowsSearchScope = url => url.Contains(Name, StringComparison.Ordinal) ? null : true;
                break;
            case "read from its server":
                mailbox = Holding(world, world.Add(new Mailbox(new ComStoreDetail(Address, "AA40", 0, false), null, Address, null)));
                world.Connect(800);
                break;
            case "a shared mailbox the index holds nothing of":
                Mailbox account = world.Account(Address, "AA40", "1a2b");
                account.Holding(world, "Inbox", 3);
                mailbox = world.Shared("Sales", "AA20", account);
                Folder inbox = mailbox.Holding(world, "Inbox", 0);
                for (int i = 0; i < 5; i++)
                {
                    world.Put(inbox, "Old mail", Noon.AddDays(-9 - i));
                }

                break;
            case "only its headers are here":
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b"));
                world.Connect(500);
                break;
            case "no connection":
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b"));
                world.Connect(300);
                break;
            case "two places in the index":
                // Of which nothing says that one is its own: the signature their numbers are made of does not read.
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b", signature: string.Empty));
                Holding(world, world.OldCopy(mailbox, "3c4d"));
                break;
            case "kept only partly":
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b"));
                world.Profile.AddAccount(Address, 12);
                world.Periods = new MailboxOfflinePeriods(world.Profile.ReadSections(), null, null, false);
                break;
            case "kept only partly, by a policy":
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b"));
                world.Periods = new MailboxOfflinePeriods(Array.Empty<ProfileRegistryEntry>(), 12, 0, false);
                break;
            case "an IMAP account":
                mailbox = Holding(world, world.Imap(Address));
                break;
            case "an account that was just added":
                mailbox = world.Account(Address, "AA40", "1a2b");
                mailbox.Holding(world, "Inbox", 0);
                break;
            case "nothing says how much is kept":
                mailbox = Holding(world, world.Account(Address, "AA40", "1a2b"));
                world.Periods = null;
                break;
            case "folders that would not read":
                mailbox = Holding(world, world.DataFile(Name));
                SearchWorld failing = world;
                world.Before = (step, _) =>
                {
                    if (step == "folders" && failing.Counted[^1] == Name)
                    {
                        throw new InvalidOperationException("Outlook gives no list of these folders.");
                    }
                };
                break;
            case "a folder that does not open":
                mailbox = Holding(world, world.DataFile(Name));
                mailbox.Holding(world, "Damaged", 3).DoesNotOpen = true;
                break;
            case "Outlook does not answer for it":
                mailbox = Holding(world, world.DataFile(Name));
                SearchWorld silent = world;
                world.Before = (step, _) =>
                {
                    if (step == "folders" && silent.Counted[^1] == Name)
                    {
                        throw new OutlookBusyException("CountFolders", "GetAccounts", 5_000);
                    }
                };
                break;
            case "an unreadable mail":
            case "a mail of this minute":
            case "a mail Windows Search is still to take in":
            case "a mail missing, the service does not run":
            case "a mail missing, the service is disabled":
            case "a mail missing, Windows Search does not answer":
            case "a mail missing, Windows Search is paused":
            case "a mail missing, Windows Search is stuck":
                mailbox = Holding(world, world.DataFile(Name));
                world.Put(mailbox["Inbox"], "Damaged offer", Noon.AddDays(-9));
                break;
            case "nothing":
                mailbox = Holding(world, world.DataFile(Name));
                break;
            case "no mail in it":
                mailbox = world.DataFile(Name, indexed: false);
                mailbox.Holding(world, "Inbox", 0);
                mailbox.Holding(world, "Contacts", 40, forMail: false);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(wrong), wrong, "No such scene.");
        }

        MailService service = world.Service();
        TimeSpan later = TimeSpan.Zero;
        switch (wrong)
        {
            case "an unreadable mail":
                world.StaysOut(service);
                break;
            case "a mail Windows Search is still to take in":
                world.Windows = Working();
                later = DifferenceWatch.AnnouncementTime;
                break;
            case "a mail missing, the service does not run":
            case "a mail missing, the service is disabled":
                world.Windows = new WindowsSearchReading { Running = false };
                world.WindowsSearchIsDisabled = wrong == "a mail missing, the service is disabled";
                break;
            case "a mail missing, Windows Search does not answer":
                world.Windows = new WindowsSearchReading { Error = "no answer within 30 seconds" };
                break;
            case "a mail missing, Windows Search is paused":
                world.Windows = Paused();
                break;
            case "a mail missing, Windows Search is stuck":
                world.Windows = Working();
                later = TimeSpan.FromMinutes(23);
                break;
        }

        if (later > TimeSpan.Zero)
        {
            service.CheckSearch();
            world.GoesBy(service, later);
        }

        return service;
    }

    private static WindowsSearchReading Paused() => new() { Status = 1, PausedReason = 9, Waiting = 12, ItemsInIndex = 100 };

    private static Mailbox Holding(SearchWorld world, Mailbox mailbox)
    {
        mailbox.Holding(world, "Inbox", 5);
        return mailbox;
    }

    private static SearchFixRequest Asked(Mailbox mailbox, bool otherFixRefused = false, bool undo = false, string? direction = null) => new()
    {
        Fix = SearchFixNames.LeaveMailboxOut, StoreId = mailbox.Id, OtherFixRefused = otherFixRefused, Undo = undo, UserDirection = direction,
    };

    private static SearchFixRefusedException Refused(MailService service, SearchFixRequest request) =>
        Assert.Throws<SearchFixRefusedException>(() => new LeaveMailboxOut(service).Plan(request));

    /// <summary>The words of a refusal's rule: a sentence each, plain characters, nothing said twice in a row.</summary>
    private static void Reads(string text)
    {
        Assert.EndsWith(".", text, StringComparison.Ordinal);
        Assert.All(text, c => Assert.InRange(c, ' ', '~'));
        Assert.DoesNotContain("  ", text, StringComparison.Ordinal);
        Assert.DoesNotContain("..", text, StringComparison.Ordinal);
    }

    /// <summary>Its mail would be thrown away, and its server can be one that does not answer.</summary>
    [Fact]
    public void OneThatIsLeftOut_IsNotReadForNewMailEither()
    {
        using MailService service = Scene("read from its server", out SearchWorld world, out Mailbox mailbox);
        service.LeftOut.LeaveOut(new LeftOutMailbox { StoreEntryId = mailbox.StoreEntryId, Name = mailbox.Name, Reason = "notKeptOnThisPc", SinceUtc = Noon });

        SearchOutcome answer = service.Search(Request());

        Assert.Equal(new[] { "invoice in order" }, Subjects(answer));
        Assert.Equal(mailbox.Name, Assert.Single(answer.NotSearched!).Store);
        Assert.Equal(new[] { "Mail" }, world.SweptMailboxes);
    }

    // ================================================================ which mailbox may be left out

    [Theory]
    [InlineData("not in the index", "notInTheIndex", false)]
    [InlineData("indexed where it was before", "indexedAtAnotherPlace", false)]
    [InlineData("Windows Search is told to leave it out", "leftOutOfWindowsSearch", false)]
    [InlineData("Windows Search is told to leave it out, and has dropped it", "leftOutOfWindowsSearch", false)]
    [InlineData("read from its server", "notKeptOnThisPc", false)]
    [InlineData("a shared mailbox the index holds nothing of", "sharedNotInTheIndex", false)]
    [InlineData("only its headers are here", "headersOnly", false)]
    [InlineData("two places in the index", "sharesItsIndexStore", false)]
    [InlineData("an account that was just added", "noMailHereYet", false)]
    [InlineData("kept only partly, by a policy", "keptOnlyPartly", false)]
    [InlineData("folders that would not read", "foldersNotAllRead", false)]
    [InlineData("a folder that does not open", "foldersNotAllRead", false)]
    [InlineData("kept only partly", "keptOnlyPartly", true)]
    [InlineData("an unreadable mail", "unreadableMails", true)]
    public void OneThatNothingElseHelps_IsLeftOutAfterTheYes_AndTheNextSearchAnswersAndNamesIt(string wrong, string reason, bool otherFixRefused)
    {
        using MailService service = Scene(wrong, out SearchWorld world, out Mailbox mailbox);
        LeaveMailboxOut fix = new(service);
        SearchFixRequest request = Asked(mailbox, otherFixRefused);

        SearchFixPlan plan = fix.Plan(request);
        Assert.Equal((mailbox.Id, reason + "|" + (wrong == "an unreadable mail" ? "1" : string.Empty), true), (plan.Target, plan.State, plan.NeedsYes));
        Assert.StartsWith("'" + mailbox.Name + "' would be left out of searches, because " + LeftOutTexts.Why(reason) + ". ", plan.WhatHappens, StringComparison.Ordinal);
        string mails = wrong switch { "an unreadable mail" => "6", "an account that was just added" => "0", _ => "5" };
        Assert.Contains(
            reason == "foldersNotAllRead" ? "How many mails it holds could not be read." : "Outlook counts " + mails + " mails in it.", plan.WhatHappens, StringComparison.Ordinal);
        Assert.Contains("Every answer would then name '" + mailbox.Name + "' as not searched.", plan.WhatHappens, StringComparison.Ordinal);
        Reads(plan.WhatHappens);

        // To look changes nothing.
        Assert.Empty(service.LeftOut.Read());

        SearchFixOutcome done = fix.Apply(request, plan);
        Assert.Equal((SearchFixNames.LeaveMailboxOut, "done"), (done.Fix, done.Status));
        Assert.StartsWith("'" + mailbox.Name + "' is left out of searches from now on, because " + LeftOutTexts.Why(reason) + ".", done.Message, StringComparison.Ordinal);
        Reads(done.Message);
        Assert.All(done.Advice!, Reads);
        LeftOutMailbox mark = Assert.Single(service.LeftOut.Read());
        Assert.Equal((mailbox.StoreEntryId, mailbox.Name, reason), (mark.StoreEntryId, mark.Name, mark.Reason));
        Assert.Equal(DateTimeKind.Utc, mark.SinceUtc.Kind);
        Assert.InRange(mark.SinceUtc, DateTime.UtcNow.AddMinutes(-5), DateTime.UtcNow);

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice in order" }, Subjects(answer));
        Assert.Equal((mailbox.Name, mailbox.Id, reason), (answer.NotSearched!.Single().Store, answer.NotSearched!.Single().StoreId, answer.NotSearched!.Single().Reason));
        Assert.Single(service.LeftOut.Read());
    }

    [Theory]
    [InlineData("kept only partly", "keptOnlyPartly", "keep_all_mail")]
    [InlineData("an unreadable mail", "unreadableMails", "move_unreadable_mail")]
    public void OneARepairHelps_IsNotLeftOut_UntilTheUserSaidNoToThat(string wrong, string reason, string repair)
    {
        using MailService service = Scene(wrong, out _, out Mailbox mailbox);
        SearchFixRefusedException refused = Refused(service, Asked(mailbox));
        Assert.Equal((reason, repair), (refused.Reason, (string)refused.Instead!.Arguments["fix"]));
        Assert.StartsWith("'" + mailbox.Name + "' was not left out of searches: ", refused.Message, StringComparison.Ordinal);
        Assert.Contains("fix=" + repair + ": ask the user about that first.", refused.Message, StringComparison.Ordinal);
        Assert.EndsWith("call this again with other_fix_refused=true.", refused.Message, StringComparison.Ordinal);
        Reads(refused.Message);
        Assert.Empty(service.LeftOut.Read());
    }

    [Theory]
    [InlineData("not in the index, Windows Search works", "notInTheIndex", null)]
    [InlineData("indexed where it was before, Windows Search works", "indexedAtAnotherPlace", null)]
    [InlineData("a mail of this minute", "behind", null)]
    [InlineData("a mail Windows Search is still to take in", "behind", null)]
    [InlineData("no connection", "canBeSearched", null)]
    [InlineData("an IMAP account", "canBeSearched", null)]
    [InlineData("Outlook does not answer for it", "foldersNotAllRead", null)]
    [InlineData("nothing says how much is kept", "notChecked", null)]
    [InlineData("nothing says whether Windows Search is to take it in", "notChecked", null)]
    [InlineData("not in the index, Windows Search is paused", "windowsSearchPaused", null)]
    [InlineData("a mail missing, Windows Search is paused", "windowsSearchPaused", null)]
    [InlineData("a mail missing, the service does not run", "windowsSearchDoesNotRun", "restart_windows_search")]
    [InlineData("a mail missing, the service is disabled", "windowsSearchDisabled", null)]
    [InlineData("a mail missing, Windows Search does not answer", "windowsSearchDoesNotAnswer", null)]
    [InlineData("a mail missing, Windows Search is stuck", "windowsSearchStuck", "restart_windows_search")]
    [InlineData("nothing", "canBeSearched", null)]
    [InlineData("no mail in it", "canBeSearched", null)]
    public void OneThatTimeOrARestartHelps_OrThatCanBeSearched_IsNeverLeftOut_WhateverTheUserRefused(string wrong, string reason, string? repair)
    {
        using MailService service = Scene(wrong, out _, out Mailbox mailbox);
        foreach (bool otherFixRefused in new[] { false, true })
        {
            SearchFixRefusedException refused = Refused(service, Asked(mailbox, otherFixRefused, direction: "leave it out"));
            Assert.Equal((reason, repair), (refused.Reason, (string?)refused.Instead?.Arguments["fix"]));
            Assert.StartsWith("'" + mailbox.Name + "' was not left out of searches", refused.Message, StringComparison.Ordinal);
            Assert.DoesNotContain("other_fix_refused", refused.Message, StringComparison.Ordinal);
            Reads(refused.Message);
        }

        Assert.Empty(service.LeftOut.Read());
    }

    [Fact]
    public void ARefusal_SaysWhatIsWrong_AndThatTimeHelps()
    {
        using MailService service = Scene("not in the index, Windows Search works", out _, out Mailbox mailbox);
        Assert.Equal(
            "'Archive' was not left out of searches: that is only for a mailbox that neither time nor a repair helps. 'Archive' holds mail on "
            + "this PC, and Windows Search has not taken it into the index yet. Search again later.",
            Refused(service, Asked(mailbox)).Message);
    }

    // ================================================================ through fix_search

    /// <summary>As an AI does it: held back once, then the user's yes, which holds only for what the user was told.</summary>
    [Fact]
    public void ThroughFixSearch_ItIsLeftOutOnTheYesToWhatWasShown_AndEveryAnswerNamesItUntilItIsTakenBack()
    {
        using MailService service = Scene("an unreadable mail", out SearchWorld world, out Mailbox mailbox);
        SearchFixOffer offer = SearchWorld.Refused(service).Refusal.LeaveOut!;
        SearchFixRequest Offered(string? words = null) => new()
        {
            Fix = (string)offer.Arguments["fix"], StoreId = (string)offer.Arguments["store_id"], OtherFixRefused = (bool)offer.Arguments["other_fix_refused"],
            UserDirection = words,
        };
        SearchFixRequest request = Offered();

        Assert.StartsWith(
            "'Archive' would be left out of searches, because Windows Search cannot read some of its mails.", HeldBack(service, request), StringComparison.Ordinal);
        Assert.Empty(service.LeftOut.Read());

        // One more mail that cannot be read: the user said yes to a mailbox with one.
        world.Put(mailbox["Inbox"], "Another damaged offer", Noon.AddDays(-8));
        world.StaysOut(service);
        HeldBack(service, request);
        Assert.Empty(service.LeftOut.Read());

        Assert.Equal("done", service.FixSearch(request).Status);
        Assert.Equal((mailbox.StoreEntryId, "unreadableMails"), (Assert.Single(service.LeftOut.Read()).StoreEntryId, service.LeftOut.Read()[0].Reason));
        Assert.Equal(mailbox.Name, Assert.Single(service.Search(Request()).NotSearched!).Store);
        Assert.Equal("alreadyLeftOut", Assert.Throws<SearchFixRefusedException>(() => service.FixSearch(request)).Reason);

        // Taken back at once. The yes from before is used up, and the user's own words need none.
        Assert.Equal("done", service.FixSearch(Asked(mailbox, undo: true)).Status);
        Assert.Empty(service.LeftOut.Read());
        HeldBack(service, request);
        Assert.Empty(service.LeftOut.Read());
        SearchFixOutcome done = service.FixSearch(Offered(words: "  Leave the archive out. "));
        Assert.Equal(("done", "Leave the archive out."), (done.Status, done.UserDirection));
        Assert.Single(service.LeftOut.Read());
    }

    // ================================================================ one that Outlook does not open

    private const string Unopened = "a mailbox that Outlook does not open (2 in its list)";
    private const string UnopenedId = "UNOPENED:2:8004011D";

    /// <summary>The mailbox at place 2 does not open, and beside it stands one with a hit.</summary>
    private static MailService WithOneUnopened(out SearchWorld world, out Mailbox unopened)
    {
        world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice in order", Noon.AddDays(-2));
        unopened = world.Unopened(2, "COMException 0x8004011D");
        return world.Service();
    }

    private static SearchFixRequest ByPlace(string id = UnopenedId, bool undo = false) =>
        new() { Fix = SearchFixNames.LeaveMailboxOut, StoreId = id, Undo = undo };

    [Fact]
    public void AMailboxOutlookDoesNotOpen_CanBeLeftOut_ByItsPlaceAndWhatItAnswers()
    {
        // It has no id and no name, and every search over everything would refuse for it.
        using MailService service = WithOneUnopened(out _, out _);
        SearchRefusedException refused = SearchWorld.Refused(service);
        Assert.Equal(("notOpened", Unopened, UnopenedId), (refused.Refusal.Reason, refused.Refusal.Store, refused.Refusal.StoreId));
        Assert.Equal(UnopenedId, refused.Refusal.LeaveOut!.Arguments["store_id"]);
        Assert.StartsWith(
            "No answer, because mail could be missing from it: Outlook's list has a mailbox that Outlook does not open (2 in its list): a provider of it "
            + "would not start (MAPI_E_FAILONEPROVIDER, 0x8004011D).",
            refused.Message, StringComparison.Ordinal);
        Reads(refused.Message);

        LeaveMailboxOut fix = new(service);
        SearchFixPlan plan = fix.Plan(ByPlace());
        Assert.Equal((UnopenedId, "notOpened|"), (plan.Target, plan.State));
        Assert.Contains("How many mails it holds could not be read", plan.WhatHappens, StringComparison.Ordinal);
        fix.Apply(ByPlace(), plan);
        LeftOutMailbox mark = Assert.Single(service.LeftOut.Read());
        Assert.Equal((UnopenedId, Unopened, "notOpened"), (mark.StoreEntryId, mark.Name, mark.Reason));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice in order" }, Subjects(answer));
        NotSearchedMailbox named = Assert.Single(answer.NotSearched!);
        Assert.Equal((Unopened, UnopenedId, "notOpened"), (named.Store, named.StoreId, named.Reason));

        SearchCheckView health = service.CheckSearch();
        Assert.Equal(("complete", Unopened), (health.Verdict, Assert.Single(health.NotSearched!).Store));
        Assert.Equal("notOpened", Assert.Single(service.ListAccounts().Stores, s => s.LeftOutOfSearches != null).LeftOutOfSearches!.Reason);

        fix.Apply(ByPlace(undo: true), fix.Plan(ByPlace(undo: true)));
        Assert.Empty(service.LeftOut.Read());
        Assert.Equal("notOpened", SearchWorld.Refused(service).Refusal.Reason);
    }

    [Fact]
    public void WhenAMailboxAtItsPlaceOpens_ItIsSearched_AndIsNotCalledOneThatCameBack()
    {
        using MailService service = WithOneUnopened(out SearchWorld world, out Mailbox unopened);
        LeaveMailboxOut fix = new(service);
        fix.Apply(ByPlace(), fix.Plan(ByPlace()));
        world.Close(unopened);
        world.PutIndexed(world.DataFile(Name, position: 2).Holding(world, "Inbox", 2), "invoice in the archive", Noon.AddDays(-3));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal(new[] { "invoice in order", "invoice in the archive" }, Subjects(answer));
        Assert.Null(answer.NotSearched);

        // It can be the one that was away, or one that was never away and moved up in the list.
        Assert.Null(answer.Advice);
        Assert.Empty(service.LeftOut.Read());
    }

    [Fact]
    public void WhenItFailsInAnotherWay_OrAnotherPlaceDoes_TheYesDoesNotCoverIt()
    {
        using MailService service = WithOneUnopened(out SearchWorld world, out Mailbox unopened);
        LeaveMailboxOut fix = new(service);
        fix.Apply(ByPlace(), fix.Plan(ByPlace()));

        // It can be another mailbox: the user is asked again. The first yes is kept, for when it is that one again.
        world.Close(unopened);
        Mailbox another = world.Unopened(2, "COMException 0x80040111");
        Assert.Equal("UNOPENED:2:80040111", SearchWorld.Refused(service).Refusal.StoreId);
        world.Close(another);
        another = world.Unopened(3, "COMException 0x8004011D");
        Assert.Equal("UNOPENED:3:8004011D", SearchWorld.Refused(service).Refusal.StoreId);
        world.Close(another);
        world.Unopened(2, "COMException 0x8004011D");
        Assert.Equal(UnopenedId, Assert.Single(service.Search(Request()).NotSearched!).StoreId);
    }

    [Fact]
    public void WhenItOpensAndCannotBeSearched_ItIsLeftOutByItsOwnId_AndThePlaceSaysNothingAnyMore()
    {
        using MailService service = WithOneUnopened(out SearchWorld world, out Mailbox unopened);
        LeaveMailboxOut fix = new(service);
        fix.Apply(ByPlace(), fix.Plan(ByPlace()));
        world.Close(unopened);
        Mailbox archive = Holding(world, world.DataFile(Name, indexed: false, position: 2));

        SearchRefusal refusal = SearchWorld.Refused(service).Refusal;
        Assert.Equal(("notInTheIndex", archive.Id), (refusal.Reason, refusal.StoreId));
        fix.Apply(Asked(archive), fix.Plan(Asked(archive)));

        SearchOutcome answer = service.Search(Request());
        Assert.Equal((archive.Name, archive.Id), (Assert.Single(answer.NotSearched!).Store, answer.NotSearched![0].StoreId));
        Assert.Null(answer.Advice);
        Assert.Equal(archive.StoreEntryId, Assert.Single(service.LeftOut.Read()).StoreEntryId);
    }

    [Fact]
    public void ItsPlace_IsAnIdForThisRepairAlone()
    {
        using MailService service = WithOneUnopened(out SearchWorld world, out Mailbox unopened);
        Assert.Contains("leave_mailbox_out", Assert.Throws<ArgumentException>(() => service.Search(Request(storeId: UnopenedId))).Message, StringComparison.Ordinal);

        // It opens again, so nothing stands for it.
        world.Close(unopened);
        world.DataFile(Name, position: 2);
        Assert.Contains("Do the search again", Assert.Throws<ArgumentException>(() => new LeaveMailboxOut(service).Plan(ByPlace())).Message, StringComparison.Ordinal);
    }

    // ================================================================ one that is on the list

    [Fact]
    public void OneThatIsLeftOutAlready_IsSaidToBe_WithItsDate()
    {
        using MailService service = Scene("not in the index", out _, out Mailbox mailbox);
        service.LeftOut = new LeftOutInMemory(mailbox);
        SearchFixRefusedException refused = Refused(service, Asked(mailbox));
        Assert.Equal("alreadyLeftOut", refused.Reason);
        Assert.Contains("already, since 2026-06-28, because the index lacks most or all of its mail.", refused.Message, StringComparison.Ordinal);
        Reads(refused.Message);
        Assert.Single(service.LeftOut.Read());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TakingOneBack_NeedsNoYes_AndIsDone_AlsoWhenASearchWasFirst(bool anotherServerWasFirst)
    {
        using MailService service = Scene("not in the index", out _, out Mailbox mailbox);
        service.LeftOut = new LeftOutInMemory(mailbox) { AnotherServerWasFirst = anotherServerWasFirst };
        LeaveMailboxOut fix = new(service);
        SearchFixRequest undo = Asked(mailbox, undo: true);

        SearchFixPlan plan = fix.Plan(undo);
        Assert.Equal((mailbox.Id, false), (plan.Target, plan.NeedsYes));
        Assert.Single(service.LeftOut.Read());

        SearchFixOutcome done = fix.Apply(undo, plan);
        Assert.Equal("done", done.Status);
        Assert.StartsWith("'Archive' takes part in searches again.", done.Message, StringComparison.Ordinal);
        Assert.Empty(service.LeftOut.Read());

        // What is wrong with it is wrong still, and the next search says so.
        Assert.Equal("notInTheIndex", SearchWorld.Refused(service).Refusal.Reason);
        Assert.Equal("notLeftOut", Refused(service, undo).Reason);
    }

    /// <summary>A list Windows lets nobody change.</summary>
    private sealed class ListThatCannotBeChanged : ILeftOutMailboxes
    {
        private readonly LeftOutInMemory _list;

        internal ListThatCannotBeChanged(params Mailbox[] mailboxes) => _list = new LeftOutInMemory(mailboxes);

        public IReadOnlyList<LeftOutMailbox> Read() => _list.Read();

        public void LeaveOut(LeftOutMailbox mailbox) => throw new UnauthorizedAccessException("Access is denied.");

        public bool TakeBack(string storeEntryId) => false;

        public bool TakeBackNow(string storeEntryId) => false;
    }

    [Fact]
    public void WhereTheListCannotBeWritten_NothingIsClaimed()
    {
        using MailService service = Scene("not in the index", out _, out Mailbox mailbox);
        service.LeftOut = new ListThatCannotBeChanged();
        LeaveMailboxOut fix = new(service);
        OperationOutcomeException notLeftOut = Assert.Throws<OperationOutcomeException>(() => fix.Apply(Asked(mailbox), fix.Plan(Asked(mailbox))));
        Assert.Equal(MutationOutcome.Unchanged, notLeftOut.Outcome);
        Assert.StartsWith("'Archive' was not left out of searches: ", notLeftOut.Message, StringComparison.Ordinal);
        Assert.Contains("Access is denied.", notLeftOut.Message, StringComparison.Ordinal);

        service.LeftOut = new ListThatCannotBeChanged(mailbox);
        SearchFixRequest undo = Asked(mailbox, undo: true);
        OperationOutcomeException notBack = Assert.Throws<OperationOutcomeException>(() => fix.Apply(undo, fix.Plan(undo)));
        Assert.Equal(MutationOutcome.Unchanged, notBack.Outcome);
        Assert.StartsWith("'Archive' is still left out of searches", notBack.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("  ")]
    [InlineData("not a store id")]
    public void ItIsAboutOneMailbox_ByItsStoreId(string? storeId)
    {
        using MailService service = Scene("not in the index", out _, out _);
        ArgumentException refused = Assert.Throws<ArgumentException>(
            () => new LeaveMailboxOut(service).Plan(new SearchFixRequest { Fix = SearchFixNames.LeaveMailboxOut, StoreId = storeId }));
        Assert.Contains("store_id", refused.Message, StringComparison.Ordinal);
        Assert.Empty(service.LeftOut.Read());
    }

    [Fact]
    public void AMailboxOutlookListsTwice_IsLeftOutAndTakenBackAsOne_ByItsOneId()
    {
        SearchWorld world = SearchWorld.ListedTwice(out Mailbox own, out _);
        world.PutIndexed(own.Holding(world, "Inbox", 3), "invoice one", Noon.AddDays(-2));
        world.PutIndexed(world.DataFile("Mail").Holding(world, "Inbox", 3), "invoice in order", Noon.AddDays(-2));
        world.InWindowsSearchScope = url => !url.Contains("info@example.com", StringComparison.Ordinal);
        using MailService service = world.Service();
        LeaveMailboxOut fix = new(service);

        IReadOnlyList<StoreView> before = service.ListAccounts().Stores;
        Assert.Equal(2, before.Count(s => s.StoreId == own.Id));
        Assert.All(before, s => Assert.Null(s.LeftOutOfSearches));

        SearchFixPlan plan = fix.Plan(Asked(own));
        Assert.Equal((own.Id, "leftOutOfWindowsSearch|"), (plan.Target, plan.State));
        Assert.StartsWith("'info@example.com' would be left out", plan.WhatHappens, StringComparison.Ordinal);
        fix.Apply(Asked(own), plan);
        Assert.Equal("info@example.com", Assert.Single(service.LeftOut.Read()).Name);
        Assert.Equal(new[] { "invoice in order" }, Subjects(service.Search(Request())));

        // list_accounts has both entries, and says of both of them that no search covers them.
        IReadOnlyList<StoreView> after = service.ListAccounts().Stores;
        Assert.Equal(new[] { own.Id, own.Id }, after.Where(s => s.LeftOutOfSearches != null).Select(s => s.StoreId));
        Assert.All(after.Where(s => s.LeftOutOfSearches != null), s => Assert.Equal("leftOutOfWindowsSearch", s.LeftOutOfSearches!.Reason));

        fix.Apply(Asked(own, undo: true), fix.Plan(Asked(own, undo: true)));
        Assert.Empty(service.LeftOut.Read());
    }

    // ================================================================ what outlook_health says of one

    [Fact]
    public void OutlookHealth_ComparesWhatSearchesCover_AndNamesWhatTheyLeaveOut()
    {
        using MailService service = Scene("not in the index", out SearchWorld world, out Mailbox mailbox);
        SearchCheckView with = service.CheckSearch();
        Assert.Equal(("cannotJudge", null), (with.Verdict, with.NotSearched));
        Assert.Equal(new[] { "Mail", "Archive" }, with.Mailboxes!.Select(m => m.Store));

        service.LeftOut = new LeftOutInMemory(mailbox);
        world.Counted.Clear();
        SearchCheckView without = service.CheckSearch();
        Assert.Equal("complete", without.Verdict);
        Assert.Equal("Mail", Assert.Single(without.Mailboxes!).Store);
        NotSearchedMailbox named = Assert.Single(without.NotSearched!);
        Assert.Equal((mailbox.Name, mailbox.Id, "notInTheIndex", Noon.AddDays(-3)), (named.Store, named.StoreId, named.Reason, named.Since));
        Assert.EndsWith(" Searches leave out 'Archive', as the user chose.", without.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(Name, world.Counted);

        // One that is closed in Outlook is not named: no search would cover it.
        world.Close(mailbox);
        using MailService later = world.Service(new LeftOutInMemory(mailbox));
        SearchCheckView closed = later.CheckSearch();
        Assert.Null(closed.NotSearched);
        Assert.DoesNotContain(Name, closed.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void WhereEveryMailboxIsLeftOut_OutlookHealthDoesNotCallThatComplete()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service(new LeftOutInMemory(inbox.Mailbox));
        SearchCheckView check = service.CheckSearch();
        Assert.Empty(check.Mailboxes!);
        Assert.Equal("No mailbox is open in Outlook that searches cover. Searches leave out 'alice@example.com', as the user chose.", check.Message);
    }
}
