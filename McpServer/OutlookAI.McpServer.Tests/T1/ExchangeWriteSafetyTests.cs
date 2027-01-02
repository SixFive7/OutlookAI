// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What keeps a live run on the Exchange VM to its test account. Here: whom a test may write to. Below: the run's marker, the
/// check of each item, the gate of the tests' MCP client, and what the mailboxes held before the run.
/// </summary>
public sealed class RecipientAllowlistTests
{
    private const string Hub = "test-account@example.invalid";
    private static readonly RecipientAllowlist Allowlist = new(new[] { Hub });

    [Theory]
    [InlineData("test-account@example.invalid", true)]
    [InlineData("TEST-ACCOUNT@EXAMPLE.INVALID", true)]
    [InlineData("  test-account@example.invalid  ", true)]
    [InlineData("Test Account <test-account@example.invalid>", true)]
    [InlineData("SMTP:test-account@example.invalid", true)]
    [InlineData("someone@example.invalid", false)]
    [InlineData("Test Account", false)]
    [InlineData("test-account@example.invalid.test", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void OnlyTheHubsOwnAddressIsAllowed(string? entry, bool allowed)
    {
        Assert.Equal(allowed, Allowlist.IsAllowed(entry));
    }

    [Fact]
    public void AFieldIsSplitOnSemicolonsAndCommas_AndEveryEntryMustBeTheHub()
    {
        Assert.Equal(new[] { Hub, Hub }, RecipientAllowlist.Split(Hub + "; " + Hub + ",  "));
        Assert.Empty(RecipientAllowlist.Split(null));
        Assert.Empty(RecipientAllowlist.Split(" ; , "));

        Assert.Null(Allowlist.RefusalFor(new string?[] { Hub, null, "Hub <" + Hub + ">;" + Hub }, "new_draft"));

        string refusal = Allowlist.RefusalFor(new string?[] { Hub + "; stranger@example.invalid", "other@example.invalid" }, "forward_draft")!;
        Assert.StartsWith(RecipientAllowlist.Refused, refusal, StringComparison.Ordinal);
        Assert.Contains("'stranger@example.invalid'", refusal, StringComparison.Ordinal);
        Assert.Contains("'other@example.invalid'", refusal, StringComparison.Ordinal);
        Assert.Contains("forward_draft", refusal, StringComparison.Ordinal);
        Assert.Throws<InvalidOperationException>(() => Allowlist.Assert(new string?[] { "stranger@example.invalid" }, "send"));
    }

    [Fact]
    public void AnItemsRecipientsAreCounted_NeverNamed_AndAnUnreadableOneIsRefused()
    {
        Assert.Null(Allowlist.RefusalForItem(new string?[] { Hub, Hub.ToUpperInvariant() }, "send"));

        string strangers = Allowlist.RefusalForItem(new string?[] { Hub, "real.person@example.invalid" }, "send")!;
        Assert.Contains("2 recipient(s), 1 of them not the hub", strangers, StringComparison.Ordinal);
        Assert.DoesNotContain("real.person", strangers, StringComparison.Ordinal);

        Assert.Contains("1 whose address could not be read", Allowlist.RefusalForItem(new string?[] { Hub, null }, "send")!, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubsPlusAddressesAreTheHub_AndAMarkedNameResolvesToNobody()
    {
        RecipientAllowlist marked = new(new[] { Hub }, "oair20261008153000");

        Assert.True(marked.IsAllowed("test-account+cc-x@example.invalid"));
        Assert.True(marked.IsAllowed("Cc <TEST-ACCOUNT+bcc@EXAMPLE.INVALID>"));
        Assert.False(marked.IsAllowed("test-account+x@other.invalid"));
        Assert.False(marked.IsAllowed("someone+test-account@example.invalid"));
        Assert.False(marked.IsAllowed("+x@example.invalid"));
        Assert.Equal("test-account+cc-1@example.invalid", marked.PlusAddress("cc-1"));

        Assert.True(marked.IsAllowed("not a valid address p4oair20261008153000"));
        Assert.False(marked.IsAllowed("not a valid address"));
        Assert.False(marked.IsAllowed("someone oair20261008153000@example.invalid"));
        Assert.False(Allowlist.IsAllowed("not a valid address p4oair20261008153000"));

        // Read off an item, a name with no address is refused: such a draft cannot be sent from here.
        Assert.NotNull(marked.RefusalForItem(new string?[] { Hub, "not a valid address p4oair20261008153000" }, "send"));
        Assert.Null(marked.RefusalForItem(new string?[] { Hub, "test-account+cc@example.invalid" }, "send"));
    }

    [Fact]
    public void TheAllowlistHoldsPlainAddresses_AndAtLeastOne()
    {
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(new[] { "Test Account" }));
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(new[] { Hub + ";other@example.invalid" }));
    }
}

/// <summary>The marker every item of a run carries (<see cref="LiveRunMarker"/>), by which the sweep knows whose it is.</summary>
public sealed class LiveRunMarkerTests
{
    private static readonly DateTime When = new(2026, 10, 8, 15, 30, 0, DateTimeKind.Utc);

    [Fact]
    public void TheRunnersMarkerIsUsed_AndSaidToBeRecorded()
    {
        (string marker, bool recorded) = LiveRunMarker.Decide(" oair20261008153000 ", When, Guid.Empty);
        Assert.Equal("oair20261008153000", marker);
        Assert.True(recorded);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("short")]
    [InlineData("OAIR20261008153000")]
    [InlineData("oair-2026-10-08")]
    [InlineData("oair2026100815300'0")]
    public void WithoutAWellFormedOne_TheProcessMakesItsOwn_WhichNothingRecorded(string? fromRunner)
    {
        (string marker, bool recorded) = LiveRunMarker.Decide(fromRunner, When, new Guid("0123456789abcdef0123456789abcdef"));
        Assert.Equal("oaix2026100815300001234567", marker);
        Assert.False(recorded);
        Assert.True(LiveRunMarker.IsWellFormed(marker));
    }

    [Fact]
    public void PriorMarkers_AreTheWellFormedOnes_OnceEach_NeverThisRuns()
    {
        Assert.Equal(
            new[] { "oair20261007100000", "oair20261006100000" },
            LiveRunMarker.ParsePrior("oair20261007100000; bad , oair20261006100000,oair20261007100000,oair20261008153000", "oair20261008153000"));
        Assert.Empty(LiveRunMarker.ParsePrior(null, "oair20261008153000"));
        Assert.Empty(LiveRunMarker.ParsePrior("  ", "oair20261008153000"));
    }

    [Fact]
    public void OnlyTheExchangeTestAccount_RefusesAnUnrecordedMarker()
    {
        Assert.Contains(LiveRunMarker.EnvironmentVariable, LiveRunMarker.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: false)!, StringComparison.Ordinal);
        Assert.Null(LiveRunMarker.RefusalFor(LiveMachineProfile.ExchangeTestAccount, recorded: true));
        foreach (LiveMachineProfile other in new[] { LiveMachineProfile.Portable, LiveMachineProfile.ExchangeGuest, LiveMachineProfile.Production })
        {
            Assert.Null(LiveRunMarker.RefusalFor(other, recorded: false));
        }
    }

    [Fact]
    public void AFixturesMarker_EndsWithTheRunsAndIsLongEnoughForTheMailersDeleteFilter()
    {
        string fixture = LiveRunMarker.ForFixture("p4");
        Assert.StartsWith("p4", fixture, StringComparison.Ordinal);
        Assert.EndsWith(LiveRunMarker.Current, fixture, StringComparison.Ordinal);
        Assert.True(LiveRunMarker.Current.Length >= 12);
    }
}

/// <summary>Whether a test may touch an item (<see cref="LiveRunItemCheck"/>): only one of this run, in the hub.</summary>
public sealed class LiveRunItemCheckTests
{
    private const string Hub = "test-account@example.invalid";
    private const string Marker = "oair20261008153000";
    private static readonly LiveRunItemCheck Check = new(Hub, Marker, new RecipientAllowlist(new[] { Hub }));
    private static readonly string Subject = LiveOutlookTestMailer.SubjectTag + " p4" + Marker + " seed";

    [Fact]
    public void ANewItemsSubjectMustCarryTheTagAndTheRunsMarker()
    {
        Assert.Null(Check.RefusalForNewSubject(Subject, "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject(LiveOutlookTestMailer.SubjectTag + " p4oair20261007100000 seed", "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject("p4" + Marker + " seed", "new_draft"));
        Assert.NotNull(Check.RefusalForNewSubject(null, "new_draft"));
    }

    [Fact]
    public void AnItemIsThisRunsOnly_InTheHub_WithTheTagAndTheMarker()
    {
        Assert.Null(Check.RefusalForReading(Hub, "RE: " + Subject, null, Array.Empty<string?>(), "update_draft", addressesMail: false));
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading("real-mailbox@example.invalid", Subject, null, Array.Empty<string?>(), "move_mail", false)!, StringComparison.Ordinal);
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading(Hub, "Real mail", null, Array.Empty<string?>(), "open_in_outlook", false)!, StringComparison.Ordinal);
        Assert.Contains(LiveRunItemCheck.Refused, Check.RefusalForReading(Hub, LiveOutlookTestMailer.SubjectTag + " an earlier run", null, Array.Empty<string?>(), "discard_draft", false)!, StringComparison.Ordinal);
    }

    [Fact]
    public void WhenTheOperationAddressesMail_SenderAndEveryRecipientMustBeTheHub()
    {
        Assert.Null(Check.RefusalForReading(Hub, Subject, Hub, new string?[] { Hub }, "replyall_draft", addressesMail: true));
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, Hub, new string?[] { Hub, "person@example.invalid" }, "replyall_draft", true)!, StringComparison.Ordinal);
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, "person@example.invalid", Array.Empty<string?>(), "reply_draft", true)!, StringComparison.Ordinal);
        Assert.StartsWith(RecipientAllowlist.Refused, Check.RefusalForReading(Hub, Subject, null, new string?[] { Hub }, "send", true)!, StringComparison.Ordinal);
    }
}

/// <summary>
/// The writes to a mail on the Exchange VM's test account, in the test process (<see cref="LiveGuardedOutlookSession"/>): what
/// reaches the product's session and what is refused before it.
/// </summary>
public sealed class LiveGuardedMailWriteTests
{
    private const string Hub = "test-account@example.invalid";
    private const string RealMailbox = "real-mailbox@example.invalid";
    private const string HubStoreId = "hub-store-id";
    private const string Marker = "oair20261008153000";
    private const string EntryId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF01";
    private const string SavedEntryId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF02";
    private const string NotThere = ComErrorTokens.ItemNotFound;
    private const string DidNotRead = "COMException 0x80004005";
    private static readonly string Subject = LiveOutlookTestMailer.SubjectTag + " p4" + Marker + " seed";
    private static readonly string InHub = TestFolders.FolderEntryId(Hub, "Inbox/Test folder");
    private static readonly string Elsewhere = TestFolders.FolderEntryId(RealMailbox, "Inbox");
    private static readonly ComDraftBody Body = ComDraftBody.FromText("made up");

    /// <summary>Every write of the session that names a mail, and the call that makes it.</summary>
    private static readonly Dictionary<string, Action<IOutlookSession>> Writes = new(StringComparer.Ordinal)
    {
        [nameof(IOutlookSession.TryDisplayItem)] = s => s.TryDisplayItem(EntryId, null, out _),
        [nameof(IOutlookSession.TryMoveItemToFolder)] = s => s.TryMoveItemToFolder(EntryId, null, InHub, out _),
        [nameof(IOutlookSession.TryCreateDerivedDraft)] = s => s.TryCreateDerivedDraft(
            EntryId, null, ComDerivedDraftKind.Forward, new[] { Hub }, Body, false, null, null, out _, out _),
        [nameof(IOutlookSession.TryUpdateDraft)] = s => s.TryUpdateDraft(
            EntryId, null, Body, null, null, null, null, null, null, null, Array.Empty<string>(), Array.Empty<string>(), null, false, out _),
        [nameof(IOutlookSession.TryDiscardDraft)] = s => s.TryDiscardDraft(EntryId, null, out _),
        [nameof(IOutlookSession.TrySaveOpenDraft)] = s => s.TrySaveOpenDraft(EntryId, null, out _),
        [nameof(IOutlookSession.TrySendDraft)] = s => s.TrySendDraft(EntryId, null, "hash", null, out _),
    };

    public static TheoryData<string> EveryWrite => new(Writes.Keys);

    /// <summary>
    /// A guarded session of a profile with the hub. Every reading of a mail answers by its store through
    /// <paramref name="reading"/>: the mailbox it is in, or why it was not read. A draft that a write saved answers through
    /// <paramref name="savedReading"/> when a test gives one.
    /// </summary>
    private static LiveGuardedOutlookSession Session(
        List<string> written,
        Func<string?, (string? Store, string? Error)> reading,
        string recipient = Hub,
        bool recipientsComplete = true,
        Func<string?, (string? Store, string? Error)>? savedReading = null)
    {
        ComRecipientInfo[] recipients = { new("to", "made up", recipient) };
        Func<object?[]?, object?> Answer(int error, Func<string, object> item) => args =>
        {
            (string? store, string? why) = ((string?)args![0] == SavedEntryId ? savedReading! : reading)((string?)args[1]);
            args[error] = why;
            return store == null ? null : item(store);
        };

        IOutlookSession inner = StandInSession.Create(new[] { new ComStoreDetail(Hub, HubStoreId, 0, true) }, script: s =>
        {
            s.Answering(nameof(IOutlookSession.TryReadItem), Answer(4, store => new ComItemDetail(
                EntryId, store, null, 43, Subject, "made up", Hub, null, null, recipients, string.Empty, 0, "text", Array.Empty<ComAttachmentInfo>(),
                null, null, null, null, null, recipientsComplete: recipientsComplete)));
            s.Answering(nameof(IOutlookSession.TryGetSendableDraftState), Answer(2, store => new ComSendableDraftState(
                EntryId, null, store, null, Subject, false, string.Empty, Hub, recipients, recipientsComplete: recipientsComplete)));
            s.Answering(nameof(IOutlookSession.TryGetMailInfo), Answer(2, store => new ComDraftInfo(
                SavedEntryId, store, null, null, null, Subject, Hub, null, null, recipients, recipientsComplete: recipientsComplete)));
            foreach (string write in Writes.Keys)
            {
                s.Answering(write, args =>
                {
                    written.Add(write);
                    if (write == nameof(IOutlookSession.TryCreateDerivedDraft))
                    {
                        args![^2] = savedReading == null ? null : SavedEntryId;
                    }

                    return write == nameof(IOutlookSession.TrySaveOpenDraft) ? false : null;
                });
            }
        });
        return new LiveGuardedOutlookSession(inner, new LiveRunItemCheck(Hub, Marker, new RecipientAllowlist(new[] { Hub }, Marker)));
    }

    private static void Refused(List<string> written, Action write, string refused = LiveRunItemCheck.Refused)
    {
        Assert.StartsWith(refused, Assert.Throws<InvalidOperationException>(write).Message, StringComparison.Ordinal);
        Assert.Empty(written);
    }

    [Fact]
    public void AMove_GoesToAFolderOfTheHubAlone()
    {
        List<string> written = new();
        LiveGuardedOutlookSession session = Session(written, _ => (Hub, null));

        foreach (string folder in new[] { Elsewhere, "00" })
        {
            Refused(written, () => session.TryMoveItemToFolder(EntryId, null, folder, out _));
            Refused(written, () => session.TryMoveItemToFolder(EntryId, HubStoreId, folder, out _, anyClass: true));
        }

        session.TryMoveItemToFolder(EntryId, null, InHub, out _);
        Assert.Equal(new[] { nameof(IOutlookSession.TryMoveItemToFolder) }, written);
    }

    [Theory]
    [MemberData(nameof(EveryWrite))]
    public void AMailThatOpensAndCannotBeRead_IsNotWritten(string write)
    {
        List<string> written = new();
        Refused(written, () => Writes[write](Session(written, _ => (null, DidNotRead))));

        // The first store opened it, so what the hub says of the same ID does not count.
        Refused(written, () => Writes[write](Session(written, store => (null, store == null ? DidNotRead : NotThere))));
        Refused(written, () => Writes[write](Session(written, store => (null, store == null ? NotThere : DidNotRead))));
    }

    [Theory]
    [MemberData(nameof(EveryWrite))]
    public void AMailThatIsNowhere_IsTheProductsToAnswer_AndOneInTheHubIsJudgedThere(string write)
    {
        List<string> written = new();
        Writes[write](Session(written, _ => (null, NotThere)));
        Assert.Equal(new[] { write }, written);

        written.Clear();
        Writes[write](Session(written, store => store == HubStoreId ? (Hub, null) : (null, NotThere)));
        Assert.Equal(new[] { write }, written);

        written.Clear();
        Refused(written, () => Writes[write](Session(written, _ => (RealMailbox, null))));
    }

    [Fact]
    public void ADraftWhoseRecipientsWereNotAllRead_IsNotSent()
    {
        List<string> written = new();
        Refused(
            written, () => Session(written, _ => (Hub, null), recipientsComplete: false).TrySendDraft(EntryId, null, "hash", null, out _), RecipientAllowlist.Refused);
        Refused(
            written, () => Session(written, _ => (Hub, null), recipientsComplete: false).TryCreateDerivedDraft(
                EntryId, null, ComDerivedDraftKind.ReplyAll, Array.Empty<string>(), Body, false, null, null, out _, out _), RecipientAllowlist.Refused);
    }

    [Theory]
    [InlineData(Hub, null, null)]
    [InlineData("person@example.invalid", null, RecipientAllowlist.Refused)]
    [InlineData(Hub, DidNotRead, LiveRunItemCheck.Refused)]
    [InlineData(Hub, NotThere, LiveRunItemCheck.Refused)]
    public void TheDraftThatAForwardSaved_IsReadBackInTheHub_AndWhoeverItAddressesIsTheHub(string recipient, string? error, string? refused)
    {
        LiveGuardedOutlookSession session = Session(
            new List<string>(), _ => (Hub, null), recipient,
            savedReading: store => store == HubStoreId && error == null ? (Hub, null) : (null, error ?? NotThere));
        void Forward()
        {
            session.TryCreateDerivedDraft(EntryId, null, ComDerivedDraftKind.Forward, new[] { Hub }, Body, false, null, null, out _, out _);
        }

        if (refused == null)
        {
            Forward();
            return;
        }

        Assert.StartsWith(refused, Assert.Throws<InvalidOperationException>(Forward).Message, StringComparison.Ordinal);
    }
}

/// <summary>From which account the tests' own mailer saves and sends a mail (<see cref="LiveOutlookTestMailer.SetSendingAccount"/>).</summary>
public sealed class SendingAccountOfATestMailTests
{
    private const string Hub = "test-account@example.invalid";

    [Theory]
    [InlineData("real-mailbox@example.invalid")]
    [InlineData("real-mailbox@example.invalid", "test-account@example.invalid.test", null)]
    [InlineData]
    public void WithoutTheHubsAccountInTheProfile_ItThrows_BeforeTheMailIsTouched(params string?[] addresses)
    {
        StandInProfile profile = new(addresses);
        StandInMail mail = new();

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => LiveOutlookTestMailer.SetSendingAccount(profile, mail, Hub));

        Assert.Contains("no account with the address of the test mailbox", refused.Message, StringComparison.Ordinal);
        Assert.Equal(0, mail.Asked);
    }

    public sealed class StandInProfile(IReadOnlyList<string?> addresses)
    {
        public StandInAccounts Accounts { get; } = new(addresses);
    }

    /// <summary>Outlook's list of accounts, counted from 1.</summary>
    public sealed class StandInAccounts(IReadOnlyList<string?> addresses)
    {
        public int Count => addresses.Count;

        public StandInAccount this[int position] => new(addresses[position - 1]);
    }

    public sealed record StandInAccount(string? SmtpAddress);

    public sealed class StandInMail
    {
        public int Asked { get; private set; }

        public object? SendUsingAccount
        {
            get
            {
                Asked++;
                return null;
            }

            set => Asked++;
        }
    }
}

/// <summary>
/// No live test reaches the product past the guard of the Exchange VM's test account: what it writes goes through
/// <see cref="LiveMailServices"/>, through the tests' own mailer, or through the server and its gate. Read from the compiled code.
/// </summary>
public sealed class LiveTestsWriteThroughTheGuardTests
{
    /// <summary>The members of a session that the guard checks first, read from the guard itself.</summary>
    private static readonly HashSet<string> Checked = IlReader.BodiesOf(typeof(LiveGuardedOutlookSession))
        .Where(body => body.IsPublic && IlReader.CalleesOf(body).Any(c => c.Name.StartsWith("Refuse", StringComparison.Ordinal)))
        .Select(body => body.Name)
        .ToHashSet(StringComparer.Ordinal);

    /// <summary>Why <paramref name="body"/> goes past the guard, or null.</summary>
    private static string? PastTheGuard(MethodBase body)
    {
        List<MethodBase> callees = IlReader.Read(body).Where(i => i.Method != null).Select(i => i.Method!).ToList();
        bool makesAService = callees.Any(c => c.DeclaringType == typeof(MailService) && (c.IsConstructor || c.Name == nameof(MailService.CreateDefault)));
        if (makesAService && !callees.Any(c => c.IsConstructor && c.DeclaringType!.Assembly == body.Module.Assembly && typeof(IComGateway).IsAssignableFrom(c.DeclaringType)))
        {
            return "makes a MailService of its own, and LiveMailServices.CreateDefault makes the guarded one";
        }

        MethodBase? write = callees.FirstOrDefault(c => Checked.Contains(c.Name) && typeof(IOutlookSession).IsAssignableFrom(c.DeclaringType));
        return write == null || callees.Any(c => c.DeclaringType == typeof(LiveMailServices) && c.Name == nameof(LiveMailServices.Guarded))
            ? null
            : "calls " + write.Name + " on a session of its own, and LiveMailServices.Guarded puts the guard before one";
    }

    [Fact]
    public void NoLiveTestMakesItsOwnService_OrWritesThroughAnUnguardedSession()
    {
        Type[] theGuard = { typeof(LiveGuardedOutlookSession), typeof(LiveMailServices) };
        List<string> problems = new();
        int bodies = 0;
        foreach (Type type in typeof(LiveMailServices).Assembly.GetTypes().Where(t => !t.IsNested && !theGuard.Contains(t)))
        {
            // A class of T3 whose tests are not live talks to stand-ins and to no Outlook.
            bool live = Traits.IsLiveClass(type);
            bool holdsTests = type.GetMethods().Any(m => m.GetCustomAttributes(typeof(FactAttribute), inherit: true).Length > 0);
            if (type.Namespace is not ("OutlookAI.McpServer.Tests.T2" or "OutlookAI.McpServer.Tests.T3") || (holdsTests && !live))
            {
                continue;
            }

            foreach (MethodBase body in IlReader.WithNestedTypes(type).SelectMany(IlReader.BodiesOf))
            {
                bodies++;
                if (PastTheGuard(body) is { } why)
                {
                    problems.Add(type.Name + ", in " + body.DeclaringType!.Name + "." + body.Name + ": " + why + ".");
                }
            }
        }

        Assert.Empty(problems);
        Assert.InRange(bodies, 2000, int.MaxValue);
    }

    [Fact]
    public void TheCheck_SeesBothWays_AndLetsTheGuardedOnesThrough()
    {
        Assert.Contains(nameof(IOutlookSession.TryMoveItemToFolder), Checked);
        Assert.Contains(nameof(IOutlookSession.TrySendDraft), Checked);
        Assert.Contains(nameof(IOutlookSession.TryCreateContact), Checked);
        Assert.DoesNotContain(nameof(IOutlookSession.TryReadItem), Checked);

        string? Of(string control) => PastTheGuard(typeof(LiveTestsWriteThroughTheGuardTests).GetMethod(control, BindingFlags.Static | BindingFlags.NonPublic)!);
        Assert.Contains("MailService of its own", Of(nameof(MakesTheProductsService)), StringComparison.Ordinal);
        Assert.Contains("MailService of its own", Of(nameof(MakesAServiceOverTheProductsGateway)), StringComparison.Ordinal);
        Assert.Contains("TryDiscardDraft", Of(nameof(WritesThroughItsOwnSession)), StringComparison.Ordinal);
        Assert.Null(Of(nameof(WritesThroughTheGuard)));
        Assert.Null(Of(nameof(ReadsThroughItsOwnSession)));
    }

    private static MailService MakesTheProductsService() => MailService.CreateDefault();

    private static MailService MakesAServiceOverTheProductsGateway() => new(new ComGateway());

    private static object? WritesThroughItsOwnSession(OutlookComSession session) => session.TryDiscardDraft("id", null, out _);

    private static object? WritesThroughTheGuard(OutlookComSession session) => LiveMailServices.Guarded(session).TryDiscardDraft("id", null, out _);

    private static object? ReadsThroughItsOwnSession(OutlookComSession session) => session.TryReadItem("id", null, false, false, out _);
}

/// <summary>What the tests' MCP client may ask of the server on the Exchange VM's test account (<see cref="StdioHubOnlyGate"/>).</summary>
public sealed class StdioHubOnlyGateTests
{
    private const string Hub = "test-account@example.invalid";
    private const string Marker = "oair20261008153000";
    private static readonly LiveRunItemCheck Check = new(Hub, Marker, new RecipientAllowlist(new[] { Hub }));
    private static readonly string Subject = LiveOutlookTestMailer.SubjectTag + " p4" + Marker + " seed";
    private const string EntryId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF01";

    private static JsonElement Args(object arguments) => JsonSerializer.SerializeToElement(arguments);

    [Fact]
    public void ANewDraft_ComesFromTheHub_GoesToTheHub_AndCarriesTheTagAndTheMarker()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        Assert.Null(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, cc = Hub, subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = "real-mailbox@example.invalid", to = Hub, subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = "person@example.invalid", subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, bcc = "person@example.invalid", subject = Subject })));
        Assert.NotNull(gate.RefusalFor("new_draft", Args(new { account = Hub, to = Hub, subject = "no tag" })));
    }

    [Fact]
    public void AReplyToAHit_NeedsAHitThisClientSaw_ThisRunsAndFromTheHub()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        Assert.Contains("no search or thread result", gate.RefusalFor("reply_draft", Args(new { id = "h12" }))!, StringComparison.Ordinal);

        gate.Observe(Args(new
        {
            hits = new object[]
            {
                new { id = "h12", subject = Subject, store = Hub, fromAddress = Hub },
                new { id = "h13", subject = Subject, store = Hub, fromAddress = "person@example.invalid" },
                new { id = "h14", subject = "Real mail", store = Hub, fromAddress = Hub },
                new { id = "h15", subject = Subject, store = "real-mailbox@example.invalid", fromAddress = Hub },
            },
        }));

        Assert.Null(gate.RefusalFor("reply_draft", Args(new { id = "h12" })));
        Assert.Null(gate.RefusalFor("replyall_draft", Args(new { id = "h12", cc = Hub })));
        Assert.NotNull(gate.RefusalFor("replyall_draft", Args(new { id = "h12", cc = "person@example.invalid" })));
        Assert.NotNull(gate.RefusalFor("reply_draft", Args(new { id = "h13" })));
        Assert.Null(gate.RefusalFor("forward_draft", Args(new { id = "h13", to = Hub })));
        Assert.NotNull(gate.RefusalFor("forward_draft", Args(new { id = "h12", to = "person@example.invalid" })));
        Assert.NotNull(gate.RefusalFor("open_in_outlook", Args(new { id = "h14" })));
        Assert.NotNull(gate.RefusalFor("move_mail", Args(new { ids = new[] { "h12", "h15" }, folder = "x" })));
        Assert.Null(gate.RefusalFor("archive_mail", Args(new { ids = new[] { "h12" } })));
        Assert.Contains("EntryID", gate.RefusalFor("send", Args(new { id = "h12" }))!, StringComparison.Ordinal);
    }

    [Fact]
    public void AMove_GoesToAFolderOfTheHubAlone_AndAnIdThatIsNoFolderIdIsTheServersToRefuse()
    {
        string inHub = TestFolders.FolderId(Hub, "Inbox/Test folder");
        string elsewhere = TestFolders.FolderId("real-mailbox@example.invalid", "Inbox");
        StdioHubOnlyGate Gate(Func<string, string?> folderStore) => new(Check, (_, _, _) => null, folderStore);
        string? Move(StdioHubOnlyGate gate, string? folder) => gate.RefusalFor("move_mail", Args(new { ids = new[] { EntryId }, folder_id = folder }));
        StdioHubOnlyGate gate = Gate(hex => TestFolders.Describe(new object?[] { hex })?.StoreDisplayName);

        Assert.Null(Move(gate, inHub));
        Assert.StartsWith(StdioHubOnlyGate.Refused, Move(gate, elsewhere)!, StringComparison.Ordinal);
        Assert.StartsWith(StdioHubOnlyGate.Refused, Move(Gate(_ => null), inHub)!, StringComparison.Ordinal);
        Assert.Null(Move(gate, "made up"));
        Assert.Null(Move(gate, null));
    }

    [Fact]
    public void AnEntryId_IsJudgedByReadingTheItem_ASendAsMail()
    {
        List<(string Tool, bool AddressesMail)> asked = new();
        StdioHubOnlyGate gate = new(Check, (id, tool, addressesMail) =>
        {
            asked.Add((tool, addressesMail));
            return tool == "discard_draft" ? "judged no" : null;
        });

        Assert.Null(gate.RefusalFor("send", Args(new { id = EntryId, confirm_token = "t" })));
        Assert.Equal("judged no", gate.RefusalFor("discard_draft", Args(new { id = EntryId })));
        Assert.Equal(new[] { ("send", true), ("discard_draft", false) }, asked);
    }

    [Fact]
    public void ReadsAndToolsThatAddressNoMailPass_AndAToolNobodyJudgedIsRefused()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        foreach (string tool in new[] { "search", "read", "thread", "list_accounts", "list_folders", "list_signatures", "outlook_health", "audit_log", "goto_folder", "show_search_results", "save_attachment", "find_folder", "wait_for_result" })
        {
            Assert.Null(gate.RefusalFor(tool, Args(new { })));
        }

        Assert.StartsWith(StdioHubOnlyGate.Refused, gate.RefusalFor("brand_new_tool", Args(new { }))!, StringComparison.Ordinal);
    }

    [Fact]
    public void ARepairOfTheSearch_IsRefused_BecauseASecondCallLikeTheFirstCarriesItOut()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        foreach (object call in new object[]
                 {
                     new { fix = "keep_all_mail", store_id = "x" },
                     new { fix = "move_unreadable_mail", folder_id = "x", user_direction = "repair it" },
                     new { fix = "leave_mailbox_out", store_id = "x", undo = true },
                 })
        {
            Assert.StartsWith(StdioHubOnlyGate.Refused, gate.RefusalFor("fix_search", Args(call))!, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void CreateFolder_MakesAFolderOnlyInTheHub_AndLeavesAnUnopenableParentToTheServer()
    {
        // An Exchange folder's entry id, as the ID tests build one, and the folder ID the tools take for it.
        byte[] entryId = new byte[46];
        byte[] uid = { 0x02, 0x60, 0x47, 0xAA, 0x10, 0x20, 0x30, 0x40, 0x50, 0x60, 0x70, 0x80, 0x90, 0xA0, 0xB0, 0xC0 };
        Array.Copy(uid, 0, entryId, 4, 16);
        entryId[20] = 0x01;
        for (int i = 0; i < 16; i++)
        {
            entryId[22 + i] = (byte)(0xD0 + i);
        }

        entryId[43] = 0x2A;
        string parentId = OutlookAI.Core.Mapi.OutlookIds.FolderIdFromEntryId(entryId);
        string? askedFor = null;

        StdioHubOnlyGate inHub = new(Check, (_, _, _) => "never asked", hex => { askedFor = hex; return Hub; });
        Assert.Null(inHub.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" })));
        Assert.Equal(Convert.ToHexString(entryId), askedFor);

        StdioHubOnlyGate elsewhere = new(Check, (_, _, _) => "never asked", _ => "real-mailbox@example.invalid");
        string? refusal = elsewhere.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" }));
        Assert.StartsWith(StdioHubOnlyGate.Refused, refusal!, StringComparison.Ordinal);
        Assert.Contains("only in the hub", refusal, StringComparison.Ordinal);

        // A parent that nothing can open, or an id that is no folder ID, is left to the server, which refuses it.
        StdioHubOnlyGate unopenable = new(Check, (_, _, _) => "never asked", _ => null);
        Assert.Null(unopenable.RefusalFor("create_folder", Args(new { parent_id = parentId, name = "x" })));
        Assert.Null(elsewhere.RefusalFor("create_folder", Args(new { parent_id = "not-a-folder-id", name = "x" })));
    }

    [Theory]
    [InlineData("create")]
    [InlineData("update")]
    [InlineData("delete")]
    [InlineData("set_default")]
    [InlineData("")]
    public void ManageSignature_IsRefused_WhateverItsAction(string action)
    {
        // Office LTSC 2024 can carry a signature, and a default set on the test account, into the mailbox, where no sweep removes
        // it. The whole tool is refused, so that a new action gets no further either.
        StdioHubOnlyGate gate = new(Check, (_, _, _) => "never asked");
        string? refusal = gate.RefusalFor("manage_signature", Args(new { action, name = "OutlookAI-McpTest-x" }));
        Assert.NotNull(refusal);
        Assert.StartsWith(StdioHubOnlyGate.Refused, refusal!, StringComparison.Ordinal);
        Assert.Contains(LiveRunFilters.LocalSignatures, refusal!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TheClient_RefusesBeforeSending_UnderTheHubOnlyPosture()
    {
        StdioHubOnlyGate gate = new(Check, (_, _, _) => null);
        await using McpStdioClient client = McpStdioClient.Unstarted(StdioWritePosture.WritableHubOnly, outlookReachingToolsAllowed: true, gate);
        InvalidOperationException refused = await Assert.ThrowsAsync<InvalidOperationException>(
            () => client.CallToolAsync("new_draft", new { account = Hub, to = "person@example.invalid", subject = Subject, body = "x", display = false }));
        Assert.StartsWith(RecipientAllowlist.Refused, refused.Message, StringComparison.Ordinal);

        await using McpStdioClient gateless = McpStdioClient.Unstarted(StdioWritePosture.WritableHubOnly, outlookReachingToolsAllowed: true);
        InvalidOperationException noGate = await Assert.ThrowsAsync<InvalidOperationException>(
            () => gateless.CallToolAsync("send", new { id = EntryId }));
        Assert.StartsWith(StdioHubOnlyGate.Refused, noGate.Message, StringComparison.Ordinal);
    }
}

/// <summary>Tagged items a store held before the run: left alone in a read-only store, and known or refused in the hub.</summary>
public sealed class ArtifactSweepPreExistingTests
{
    private const string Hub = "test-account@example.invalid";
    private const string Bystander = "real-mailbox@example.invalid";

    private static ArtifactSweepPlan Plan() => ArtifactSweepPolicy.Assess(
        new[] { Hub, Bystander }, new StoreWriteAllowlist(Hub, null, null, new[] { Bystander }));

    private static readonly Dictionary<string, int> OneBefore = new(StringComparer.OrdinalIgnoreCase) { [Bystander] = 1 };

    [Fact]
    public void ATaggedItemABystanderHeldBeforeTheRun_IsReportedAndLeftAlone()
    {
        List<string> lines = new();
        ArtifactSweepPolicy.Run(Plan(), store => store == Bystander ? 1 : 0, _ => Assert.Fail("nothing to purge"), lines.Add, OneBefore);
        string line = lines.Single(l => l.StartsWith("sweep[" + Bystander + "]", StringComparison.Ordinal));
        Assert.Contains("taggedArtifacts=0", line, StringComparison.Ordinal);
        Assert.Contains("preExisting=1", line, StringComparison.Ordinal);
    }

    [Fact]
    public void OneMoreThanBefore_IsAnArrival_AndFails()
    {
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Bystander ? 2 : 0, _ => { }, _ => { }, OneBefore));
        Assert.Contains(ArtifactSweepPolicy.Residue + ": store '" + Bystander + "' holds 1 ", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void OneFewerThanBefore_LeftAStoreNothingMayDeleteFrom_AndFails()
    {
        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), _ => 0, _ => { }, _ => { }, OneBefore));
        Assert.Contains("are gone", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubIgnoresABaseline_ItMustEndAtZero()
    {
        Dictionary<string, int> hubBefore = new(StringComparer.OrdinalIgnoreCase) { [Hub] = 3 };
        Assert.Throws<InvalidOperationException>(
            () => ArtifactSweepPolicy.Run(Plan(), store => store == Hub ? 3 : 0, _ => { }, _ => { }, hubBefore));
    }

    [Fact]
    public void TheHubsLeftovers_OfRecordedRunsAreLeftForTheSweep_AndAnUnrecordedOneRefuses()
    {
        const string Current = "oair20261008153000";
        Dictionary<string, int> byMarker = new(StringComparer.Ordinal) { [Current] = 0, ["oair20261007100000"] = 2 };

        HubLeftovers recorded = HubLeftovers.From(2, byMarker, testFolders: 1, Current);
        Assert.Equal(0, recorded.OfNoRecordedRun);
        Assert.Null(recorded.Refusal(Hub));
        Assert.Contains("2 of oair20261007100000", recorded.Describe(Hub), StringComparison.Ordinal);

        HubLeftovers unrecorded = HubLeftovers.From(3, byMarker, testFolders: 0, Current);
        Assert.Equal(1, unrecorded.OfNoRecordedRun);
        Assert.Contains(HubLeftovers.Unrecorded, unrecorded.Refusal(Hub)!, StringComparison.Ordinal);

        Assert.Contains("no tagged item, no test folder", HubLeftovers.From(0, byMarker, 0, Current).Describe(Hub), StringComparison.Ordinal);
    }
}
