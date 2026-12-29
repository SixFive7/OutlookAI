using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2, cached Exchange, ONLY WHEN NAMED: what Outlook does in a mailbox that is not one of the user's own accounts (Q109,
/// Q160, Q203 (d)), measured on the Exchange VM without a shared mailbox of its own. The real mailbox there has Full Access
/// to the test account's, so in a second Outlook profile that holds only the real mailbox's account the test account's
/// mailbox opens as somebody else's - and that is the mailbox these tests answer mail from.
/// <para>
/// Two runs, because no test writes in a mailbox that is somebody else's. The FIRST, in the profile that holds the test
/// account, puts tagged mails in it and leaves them (<see cref="LiveKeptItems"/>). The SECOND, in the other profile, where
/// every write is refused (<see cref="LiveMachineProfile.ExchangeGuest"/>), opens a new mail, replies and forwards from
/// them, reads what Outlook put in, and closes each unsaved. The next run in the first profile sweeps the mails.
/// <c>Docs/live-tier-on-the-vm.md</c>, section 4.21, has the steps.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveSharedMailboxTests
{
    /// <summary>The folder in the test account the mails for the index tests stand in, inside <see cref="ParentFolder"/>.</summary>
    internal const string NestedFolder = LiveOutlookTestMailer.TestFolderNamePrefix + "-SharedNested";

    /// <summary>The folder that holds it: the index of somebody else's mailbox drops this name (Q74 B1).</summary>
    internal const string ParentFolder = LiveOutlookTestMailer.TestFolderNamePrefix + "-Shared";

    /// <summary>How many mails stand in the nested folder: one more than the least the delegate folder tests look for.</summary>
    internal const int NestedMails = 6;

    /// <summary>How many stand in the Inbox: one to answer as HTML, one as plain text.</summary>
    internal const int InboxMails = 2;

    private const string MarkerPrefix = "sm";
    private const string HtmlLabel = "shared-html";
    private const string PlainLabel = "shared-plain";

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSharedMailboxTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "SharedMailbox")]
    [Trait("Requires", "Transport")]
    public void TaggedMails_ArePutInTheTestAccount_ForTheNextRunToRead()
    {
        // Before anything is sent: without this entry - the test account's mailbox through the other account's access - the
        // next run has no mailbox to open. Its name goes on that run's command line; the console stays on the host.
        StoreView elsewhere = Assert.Single(
            Service.ListAccounts().Stores, s => string.Equals(s.SecondViewOf, Hub, StringComparison.OrdinalIgnoreCase));
        _output.WriteLine("THE NEXT RUN: -SharedMailboxName '" + elsewhere.DisplayName + "'");

        string marker = LiveRunMarker.ForFixture(MarkerPrefix);
        List<string> nested = Enumerable.Range(1, NestedMails)
            .Select(i => LiveOutlookTestMailer.TaggedSubject(marker, "shared-nested-" + i.ToString(CultureInfo.InvariantCulture))).ToList();
        string html = LiveOutlookTestMailer.TaggedSubject(marker, HtmlLabel);
        string plain = LiveOutlookTestMailer.TaggedSubject(marker, PlainLabel);

        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, html, "A mail to answer from somebody else's mailbox, " + marker, attachmentPath: null);
        LiveOutlookTestMailer.SendSelfMail(Hub, plain, "A plain-text mail to answer from somebody else's mailbox, " + marker, attachmentPath: null, plainText: true);
        foreach (string subject in nested)
        {
            LiveOutlookTestMailer.SendSelfMail(Hub, subject, "A mail in a folder inside a folder, " + marker, attachmentPath: null);
        }

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
        LiveInboxArrival.WaitFor(session, Hub, html, sentUtc);
        LiveInboxArrival.WaitFor(session, Hub, plain, sentUtc);
        List<string> ids = nested.Select(subject => LiveInboxArrival.WaitFor(session, Hub, subject, sentUtc).EntryId).ToList();

        string path = ParentFolder + "/" + NestedFolder;
        MoveMailOutcome moved = Service.MoveMail(ids, LiveIds.EnsureTestFolder(Service, Hub, path));
        Assert.All(moved.Items, item => Assert.True(item.Ok, "move_mail: " + item.Error));
        FolderView filed = Assert.Single(LiveFolderProbe.FolderTree(Service, Hub), f => f.Path == path);
        Assert.Equal(NestedMails, filed.Items);

        LiveKeptItems.KeepForTheNextRun(
            _fixture.Settings, "the next run reads them from an Outlook profile in which this mailbox is somebody else's");
        _output.WriteLine("SEEDED: " + InboxMails.ToString(CultureInfo.InvariantCulture) + " mails in the Inbox and " + NestedMails.ToString(CultureInfo.InvariantCulture) + " in " + path + ", marked " + marker);
    }

    /// <summary>
    /// What Outlook puts in a new mail, a reply and a forward of somebody else's mailbox: which signature, from which account
    /// and for whom, whether the Signature button is open, and what choosing a signature there by hand gives. A new mail of
    /// the user's own account is the control: it must carry that account's own default, or the defaults were not in force and
    /// the rest says nothing. Every window is closed unsaved, seconds after it opened - long before Outlook saves an open one
    /// by itself - and the Drafts of both mailboxes and the tagged items are counted before and after.
    /// </summary>
    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "SharedMailbox")]
    public void MailFromSomebodyElsesMailbox_TheSignatureAndTheSenderOutlookPutsIn()
    {
        Assert.True(
            LiveWriteAccess.RefusesEveryWrite(_fixture.Settings.MachineProfile),
            "This reads somebody else's mailbox beside a real one, in a profile whose settings refuse every write; these settings allow some.");
        string shared = Assert.Single(_fixture.Settings.ExpectedDelegateStoreDisplayNames);

        using OutlookComSession session = OutlookComSession.Connect(allowStartingOutlook: true);
        string running = session.GetProfileName();
        SignatureDefaultsRow row = LivePhase4Fixture.SignatureRowOf(running, Hub)
            ?? throw new InvalidOperationException("The account is not in the running profile's account list, where its default signatures stand.");
        string ownNew = RequireTestSignature(row.NewMessage, "new mail");
        string ownReply = RequireTestSignature(row.ReplyForward, "replies and forwards");
        List<string> candidates = new() { ownNew, ownReply };

        (string marker, string htmlId, string plainId) = FindSeeds(session, shared);
        string unsaved = LiveRunMarker.ForFixture(MarkerPrefix);
        Counts before = Count(shared, marker);
        _output.WriteLine("before: " + before);

        List<string> unread = new();
        List<string> otherwise = new();
        string Read(string what, string store, string? account, OutlookComposeKind kind, string? source, string? byHand = null)
        {
            OutlookOwnSignatureReading reading = LiveOutlookTestMailer.ReadOutlookOwnSignature(
                store, account, kind, source, source == null ? unsaved : marker, byHand);
            string inserted = LiveSignatureSettingsStep.Classify(reading.SignatureRegionText, reading.DocumentText, candidates);
            _output.WriteLine($"MEASURED {what}: Outlook inserted {Role(inserted, ownNew, ownReply)}; signature region {(reading.SignatureRegionFound ? "there" : "not there")}; "
                + $"sends from {Who(reading.SendingAccount, shared)}, on behalf of {Who(reading.OnBehalfOf, shared)}; "
                + $"Signature button enabled={Show(reading.SignatureMenuEnabled)} visible={Show(reading.SignatureMenuVisible)}; error={reading.Error ?? "-"}");
            if (reading.Error != null || inserted == LiveSignatureSettingsStep.NotRead)
            {
                unread.Add(what + ": " + (reading.Error ?? "nothing to read"));
            }
            else if (kind != OutlookComposeKind.New)
            {
                // What reply_draft and forward_draft decide for the same mail: nothing may be saved here to see it done.
                SignatureDecision ours = SignatureSelector.Decide(
                    SignatureEnvironment.ReadCurrent(), SignatureRequest.AccountDefault,
                    reading.SendingAccount == null ? null : new SignatureSendingAccount(reading.SendingAccount, null), replyOrForward: true, running);
                _output.WriteLine($"DECIDED {what}: OutlookAI puts in {(ours.Name == null ? "none" : Role(ours.Name, ownNew, ownReply))}");
                if (ours.Name != inserted)
                {
                    otherwise.Add(what);
                }
            }

            if (byHand != null)
            {
                string after = reading.ByHand == null
                    ? "not tried"
                    : reading.ByHand.NotChosen ?? "chosen, and then the mail holds "
                        + Role(LiveSignatureSettingsStep.Classify(reading.ByHand.SignatureRegionText, reading.ByHand.DocumentText, candidates), ownNew, ownReply)
                        + (reading.ByHand.SignatureRegionFound ? " in the signature region" : ", no signature region");
                _output.WriteLine($"MEASURED {what}, '{byHand}' by hand: {after}");
            }

            return inserted;
        }

        string control = Read("a new mail of the user's own account", Hub, Hub, OutlookComposeKind.New, source: null);
        Read("a new mail made in somebody else's mailbox", shared, account: null, OutlookComposeKind.New, source: null);
        Read("a reply to an HTML mail there", shared, null, OutlookComposeKind.Reply, htmlId);
        Read("a forward of an HTML mail there", shared, null, OutlookComposeKind.Forward, htmlId);
        Read("a reply to a plain-text mail there", shared, null, OutlookComposeKind.Reply, plainId);
        Read("a forward of a plain-text mail there", shared, null, OutlookComposeKind.Forward, plainId);
        Read("a reply to an HTML mail there", shared, null, OutlookComposeKind.Reply, htmlId, byHand: ownNew);

        Counts now = Count(shared, marker);
        _output.WriteLine("after:  " + now);
        Assert.Equal(before, now);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, unsaved));
        Assert.True(unread.Count == 0, "could not be read: " + string.Join("; ", unread));
        Assert.True(control == ownNew, "the control does not hold: a new mail of the user's own account carries "
            + Role(control, ownNew, ownReply) + ", not that account's own default, so the other readings say nothing");
        Assert.True(otherwise.Count == 0, "OutlookAI puts another signature in than Outlook: " + string.Join("; ", otherwise));
    }

    /// <summary>What must be the same before and after: what stands in both mailboxes' Drafts, and the tagged mails there.</summary>
    private sealed record Counts(long OwnDrafts, long SharedDrafts, int SharedTagged);

    private Counts Count(string shared, string marker)
    {
        long Drafts(string store) => LiveFolderProbe.FolderTree(Service, store).Single(f => f.Path == "Drafts").Items ?? -1;
        return new Counts(Drafts(Hub), Drafts(shared), LiveOutlookTestMailer.CountTaggedArtifacts(shared, marker));
    }

    /// <summary>The two mails an earlier run left in the mailbox's Inbox, found by the markers the host handed in.</summary>
    private static (string Marker, string HtmlEntryId, string PlainEntryId) FindSeeds(OutlookComSession session, string shared)
    {
        IReadOnlyList<ComMailBrief> inbox = session.SweepFoldersNewerThan(
                DateTime.UtcNow.AddDays(-3), perFolderCap: 200, includeBodies: false, onlyStore: new(LiveIds.StoreIdOf(session, shared)))
            .Items.Where(i => i.FolderKind == "inbox").ToList();
        foreach (string prior in LiveRunMarker.Prior)
        {
            string marker = MarkerPrefix + prior;
            string? IdOf(string label) => inbox
                .FirstOrDefault(i => string.Equals(i.Subject, LiveOutlookTestMailer.TaggedSubject(marker, label), StringComparison.Ordinal))?.EntryId;
            if (IdOf(HtmlLabel) is string html && IdOf(PlainLabel) is string plain)
            {
                return (marker, html, plain);
            }
        }

        throw new InvalidOperationException("Somebody else's mailbox holds no mail of an earlier run in its Inbox: "
            + inbox.Count(i => LiveOutlookTestMailer.CarriesSubjectTag(i.Subject)).ToString(CultureInfo.InvariantCulture) + " tagged mail(s) there, "
            + LiveRunMarker.Prior.Count.ToString(CultureInfo.InvariantCulture) + " marker(s) handed in. "
            + nameof(TaggedMails_ArePutInTheTestAccount_ForTheNextRunToRead) + " puts them there, in the profile that holds the test account.");
    }

    private static string RequireTestSignature(string? name, string scope)
    {
        Assert.True(
            name != null && name.StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.Ordinal),
            "the account's own default for " + scope + " must be a test signature here (Testbed/guest/Set-SignatureSettings.ps1, before Outlook starts)");
        return name!;
    }

    private static string Role(string inserted, string ownNew, string ownReply) =>
        inserted == ownNew ? "the account's own new-mail default" : inserted == ownReply ? "the account's own reply default" : inserted;

    /// <summary>Whom an address or a name stands for, without printing either.</summary>
    private string Who(string? name, string shared)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return "nobody";
        }

        return ProfileAccountEntries.AddressEquals(name, Hub) ? "the user's own account"
            : string.Equals(name, shared, StringComparison.OrdinalIgnoreCase) ? "somebody else's mailbox"
            : "another name";
    }

    private static string Show(bool? value) => value?.ToString(CultureInfo.InvariantCulture) ?? "unread";
}
