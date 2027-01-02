// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The writes only an Exchange profile can take and no live test makes: sending on behalf of somebody, and every write into a
/// delegate or shared mailbox. The live tests write in the test account of the Exchange VM and nowhere else.
/// <para>
/// Here: which name a confirmed send writes (<see cref="OutlookComSession.OnBehalfOfToApply"/>), which accounts deliver into the
/// store a draft is in (<see cref="OutlookComSession.AccountsDeliveringInto"/>), and what the service does with them, on a
/// stand-in session that stops every confirmed send. That the send itself asks both is <see cref="SendingSessionTests"/>'s. What
/// Outlook and Exchange then do is for a person to see before a release (<c>Docs/release-manual-checks.md</c>). The folder
/// lookups on Exchange are <see cref="ReadOnlyFolderLookupTests"/>'s.
/// </para>
/// <para>The service writes audit lines for these made-up ids, into the throwaway log of this run (<c>AuditIsolation</c>).</para>
/// </summary>
public sealed class ExchangeWritePathTests
{
    /// <summary>A primary mailbox's StoreID, as read from the draft.</summary>
    private const string OwnStoreId = "0000000038A1BB1005E5101AA1BB08002B2A56C20000454D534D44422E444C4C00000000";

    /// <summary>The same mailbox's StoreID as a different retrieval path wraps it.</summary>
    private const string OwnStoreIdWrappedElsewhere = "00000000DCA740C8C042101AB4B908002B2FE18201000000454D534D44422E444C4C00000000";

    /// <summary>A delegate (shared) mailbox's StoreID: an Exchange additional mailbox no account delivers into.</summary>
    private const string DelegateStoreId = "0000000038A1BB1005E5101AA1BB08002B2A56C20000454D534D44422E444C4C0000DE1E";

    private const string OwnStore = "me@example.test";

    private const string DelegateStore = "shared@example.test";

    /// <summary>Look like EntryIDs: hex, of even length, and long enough to be taken for one.</summary>
    private static readonly string DraftId = string.Concat(Enumerable.Repeat("D1A0", 35));

    private static readonly string SourceMailId = string.Concat(Enumerable.Repeat("D1B0", 35));

    private static readonly string ReplyDraftId = string.Concat(Enumerable.Repeat("D1C0", 35));

    // ------------------------------------------------------------------ the on-behalf seam

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("\t\r\n")]
    public void ABlankOnBehalf_WritesNothingOnTheDraft(string? requested)
    {
        // The send goes out as the account itself.
        Assert.Null(OutlookComSession.OnBehalfOfToApply(requested));
    }

    [Theory]
    [InlineData("boss@example.test")]
    [InlineData("Boss@Example.TEST")]
    [InlineData("Sales Team")]
    public void AnOnBehalf_IsWrittenExactlyAsConfirmed(string requested)
    {
        // The spelling is the caller's: the service has trimmed it, and the code's hash takes either case.
        Assert.Equal(requested, OutlookComSession.OnBehalfOfToApply(requested));
    }

    // ------------------------------------------------------------------ which accounts deliver into a store

    [Fact]
    public void TheAccountsOwnStore_IsMatchedByStoreId_InAnyCase()
    {
        // The StoreID alone settles it, whatever name the person gave the mailbox.
        Assert.True(IsDeliveryStoreFor(OwnStoreId, "Renamed by the user", OwnStoreId, OwnStore));

        // In either case of the hex. The names differ here, because with equal names the fallback on the name would match too.
        Assert.True(IsDeliveryStoreFor(OwnStoreId.ToLowerInvariant(), "Renamed by the user", OwnStoreId, OwnStore));
    }

    [Fact]
    public void AStoreIdWrappedDifferently_StillMatchesByDisplayName()
    {
        // One store's id can differ with the way it was read. Without the fallback on the name such a mailbox would have no
        // account, and a send from it would be refused.
        Assert.True(IsDeliveryStoreFor(OwnStoreIdWrappedElsewhere, OwnStore, OwnStoreId, "ME@example.test"));
    }

    [Fact]
    public void OfTwoMailboxesOfOneName_ADraftGoesOutFromTheAccountOfItsOwn_AndFromNoneWhereNothingSaysWhich()
    {
        (string?, string?)[] deliveryStores = { ("AA01", "Mail"), ("AA02", "Mail"), ("AA03", "Other"), ("AA01", "Mail") };
        IReadOnlyList<int> AccountsFor(string? storeId, string? name) =>
            OutlookComSession.AccountsDeliveringInto(storeId, name, deliveryStores, isOneMailboxesName: asked => asked == "Other");

        // Two accounts deliver into the first.
        Assert.Equal([0, 3], AccountsFor("AA01", "Mail"));
        Assert.Equal([1], AccountsFor("aa02", "Mail"));

        // A third of that name, into which no account delivers, and a store that gives only its name.
        Assert.Empty(AccountsFor("AA09", "Mail"));
        Assert.Empty(AccountsFor(null, "Mail"));
        Assert.Equal([2], AccountsFor("AA03, wrapped elsewhere", "Other"));
    }

    /// <summary>Whether the one account there is delivers into the store, whose name is no other mailbox's.</summary>
    private static bool IsDeliveryStoreFor(string? storeId, string? storeName, string? deliveryStoreId, string? deliveryStoreName) =>
        OutlookComSession.AccountsDeliveringInto(storeId, storeName, new[] { (deliveryStoreId, deliveryStoreName) }, _ => true).Count == 1;

    [Fact]
    public void ADelegateMailbox_IsNoAccountsDeliveryStore()
    {
        // A delegate or shared mailbox that is no account of the profile: send refuses a draft in it, and a reply to mail there
        // gets no account.
        Assert.False(IsDeliveryStoreFor(DelegateStoreId, DelegateStore, OwnStoreId, OwnStore));
    }

    [Theory]
    [InlineData("sales@example.test", "sales@example.test (Archive)")]
    [InlineData("sales@example.test (Archive)", "sales@example.test")]
    [InlineData("sales@example.test", " sales@example.test")]
    [InlineData("Mailbox - Sales", "Sales")]
    public void ANearMissName_IsNotTheSameStore(string storeName, string deliveryStoreName)
    {
        // The whole name has to be equal. Otherwise a delegate mailbox whose name holds an account's is sent from that account.
        Assert.False(IsDeliveryStoreFor(DelegateStoreId, storeName, OwnStoreId, deliveryStoreName));
    }

    [Theory]
    [InlineData(null, null, null, null)]
    [InlineData(null, null, OwnStoreId, OwnStore)]
    [InlineData(OwnStoreId, OwnStore, null, null)]
    [InlineData(null, OwnStore, OwnStoreId, null)]
    [InlineData(OwnStoreId, null, null, OwnStore)]
    public void AnIdentityThatWouldNotRead_MatchesNothing(
        string? storeId, string? storeName, string? deliveryStoreId, string? deliveryStoreName)
    {
        // Two stores that could not be read are not the same store: the draft would go to the first account that could not be read
        // either.
        Assert.False(IsDeliveryStoreFor(storeId, storeName, deliveryStoreId, deliveryStoreName));
    }

    // ------------------------------------------------------------------ send: sent_on_behalf_of through the service

    [Theory]
    [InlineData("  boss@example.test  ", "boss@example.test")]
    [InlineData("Boss@Example.test", "Boss@Example.test")]
    [InlineData("   ", null)]
    [InlineData(null, null)]
    public void StepOne_ShowsTheOnBehalfTheCodeIsBoundTo_AndSendsNothing(string? requested, string? shown)
    {
        StandIn standIn = StandIn.WithDraft(OwnDraft());
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        SendOutcome step1 = service.Send(DraftId, confirmToken: null, sentOnBehalfOf: requested);

        Assert.Equal("confirmation_required", step1.Status);
        Assert.False(step1.Sent);
        Assert.NotNull(step1.ConfirmToken);
        Assert.Equal(shown, step1.SentOnBehalfOf);
        Assert.Empty(standIn.SendRequests);
    }

    [Fact]
    public void TheConfirmedOnBehalf_ReachesOutlook_UnderTheHashTheCodeWasGivenFor()
    {
        // The two calls may differ in spaces and case, because the hash folds both. Outlook gets the confirming call's name,
        // trimmed, and the hash that the COM layer checks again right before Send().
        ComSendableDraftState draft = OwnDraft();
        StandIn standIn = StandIn.WithDraft(draft);
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        SendOutcome step1 = service.Send(DraftId, null, " Boss@Example.test ");
        OperationOutcomeException stopped = Assert.Throws<OperationOutcomeException>(
            () => service.Send(DraftId, step1.ConfirmToken, "boss@example.test "));
        Assert.Equal(MutationOutcome.Unknown, stopped.Outcome);
        Assert.IsType<StandInStoppedTheSend>(stopped.InnerException);

        SendRequest request = Assert.Single(standIn.SendRequests);
        Assert.Equal(DraftId, request.EntryId);
        Assert.Equal(OwnStoreId, request.StoreId);
        Assert.Equal("boss@example.test", request.SentOnBehalfOfName);
        Assert.Equal(SendContentHash.Of(draft, "boss@example.test"), request.ExpectedContentHash);
        Assert.NotEqual(SendContentHash.Of(draft, null), request.ExpectedContentHash);
    }

    [Theory]
    [InlineData("boss@example.test", "other@example.test")]
    [InlineData("boss@example.test", null)]
    [InlineData(null, "boss@example.test")]
    public void AnOnBehalfThatChangedBetweenTheTwoCalls_IsRefused_AndOutlookIsNeverAskedToSend(string? confirmed, string? sentWith)
    {
        // Another sender line than the person confirmed is another mail, so the code does not cover it.
        StandIn standIn = StandIn.WithDraft(OwnDraft());
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        SendOutcome step1 = service.Send(DraftId, null, confirmed);
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => service.Send(DraftId, step1.ConfirmToken, sentWith));

        Assert.Equal("draft_changed", refusal.Reason);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(standIn.SendRequests);
    }

    // ------------------------------------------------------------------ send: a draft no account delivers into

    [Theory]
    [InlineData(null)]
    [InlineData("shared@example.test")]
    public void ADraftInAMailboxNoAccountDeliversInto_IsRefusedBeforeAnyCode_EvenWithAnOnBehalf(string? onBehalfOf)
    {
        // A draft in a delegate mailbox. Naming that mailbox as the sender does not give it an account.
        StandIn standIn = StandIn.WithDraft(DelegateDraft());
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(
            () => service.Send(DraftId, confirmToken: null, sentOnBehalfOf: onBehalfOf));

        Assert.Equal("no_sending_account", refusal.Reason);
        Assert.Empty(standIn.SendRequests);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnAccountThatDidNotOpen_IsSaidToBePossiblyTheOne(bool atTheSend)
    {
        StandIn standIn = StandIn.WithDraft(atTheSend ? OwnDraft() : Draft(DelegateStoreId, DelegateStore, null, "COMException 0x80004005"));
        standIn.SendRefusal = ComErrorTokens.With(OutlookComSession.NoSendingAccountForStore, "COMException 0x80004005");
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));
        string? code = atTheSend ? service.Send(DraftId).ConfirmToken : null;

        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(DraftId, code));

        Assert.Equal("no_sending_account", refusal.Reason);
        Assert.StartsWith("Outlook did not open one of its accounts (COMException 0x80004005)", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AStoreNoAccountDeliversInto_AtTheMomentOfSending_IsARefusal_NotAnUnknownOutcome()
    {
        // The COM layer looks again inside the send. Send() was not called, so this is a refusal and no unknown outcome.
        StandIn standIn = StandIn.WithDraft(OwnDraft());
        standIn.SendRefusal = "NoSendingAccountForStore";
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        SendOutcome step1 = service.Send(DraftId);
        SendRefusedException refusal = Assert.Throws<SendRefusedException>(() => service.Send(DraftId, step1.ConfirmToken));

        Assert.Equal("no_sending_account", refusal.Reason);
        Assert.Contains("Nothing was sent", refusal.Message, StringComparison.Ordinal);
        Assert.Single(standIn.SendRequests);
    }

    // ------------------------------------------------------------------ a reply to mail in a delegate mailbox

    [Fact]
    public void AReplyToMailNoAccountDeliversInto_ReportsItsSenderAsUnpinned_EvenWhenTheDraftNamesAnAccount()
    {
        // accountResolved says whether OutlookAI set the sending account, not whether the draft names one. Here Outlook picked the
        // sender, and the agent has to hear that.
        StandIn standIn = StandIn.WithDerivedDraft(new ComDraftCreateResult(
            new ComDraftInfo(
                ReplyDraftId,
                DelegateStore,
                DelegateStoreId,
                "Drafts",
                "folder-drafts",
                "RE: Rota",
                sendUsingAccountSmtp: OwnStore,
                conversationIndex: null,
                conversationId: "conversation-1",
                recipients: new[] { new ComRecipientInfo("to", "Rota", "rota@example.test") }),
            accountResolved: false,
            signatureInjected: true,
            movedToDrafts: false,
            initialSaveFolderName: "Drafts",
            displayed: false,
            bodyPlacedViaWordEditor: true));
        using MailService service = new MailService(new DirectGateway(standIn.AsSession));

        DraftOutcome reply = service.ReplyDraft(SourceMailId, "Noted, thanks.", display: false);

        Assert.False(reply.AccountResolved);
        Assert.Equal(DelegateStore, reply.Store);
        Assert.Equal(ReplyDraftId, reply.EntryId);
    }

    // ------------------------------------------------------------------ support

    private static ComSendableDraftState OwnDraft() => Draft(OwnStoreId, OwnStore, resolvedAccount: OwnStore);

    private static ComSendableDraftState DelegateDraft() => Draft(DelegateStoreId, DelegateStore, resolvedAccount: null);

    private static ComSendableDraftState Draft(string storeId, string store, string? resolvedAccount, string? notOpened = null)
    {
        return new ComSendableDraftState(
            DraftId,
            storeId,
            store,
            "Drafts",
            "Quarterly figures",
            isSent: false,
            "Please find the figures attached.",
            resolvedAccount,
            new[] { new ComRecipientInfo("to", "Finance", "finance@example.test") },
            attachments: null,
            bodyHtmlDigest: SendContentHash.DigestHtml("<p>Please find the figures attached.</p>"),
            accountNotOpened: notOpened);
    }

    /// <summary>What the service asked the COM layer to send.</summary>
    private sealed record SendRequest(string EntryId, string? StoreId, string ExpectedContentHash, string? SentOnBehalfOfName);

    /// <summary>
    /// Thrown where a real session would start to send. The service takes it for an answer that never came back, so the confirmed
    /// send ends there, with no mail and no line in the audit log that says it was sent.
    /// </summary>
    private sealed class StandInStoppedTheSend : Exception
    {
        public StandInStoppedTheSend()
            : base("The stand-in session stops every confirmed send before it would answer.")
        {
        }
    }

    /// <summary>
    /// A session with one draft to send, or one reply to make. It keeps what it is asked to send and refuses every other call, so
    /// that a flow that asks Outlook something new fails here.
    /// </summary>
    private sealed class StandIn
    {
        private StandIn()
        {
            AsSession = ForwardingSession.Create(Handle);
        }

        internal IOutlookSession AsSession { get; }

        internal List<SendRequest> SendRequests { get; } = new List<SendRequest>();

        /// <summary>The COM refusal token a confirmed send answers with; null stops it by throwing.</summary>
        internal string? SendRefusal { get; set; }

        private ComSendableDraftState? Draft { get; set; }

        private ComDraftCreateResult? DerivedDraft { get; set; }

        internal static StandIn WithDraft(ComSendableDraftState draft) => new StandIn { Draft = draft };

        internal static StandIn WithDerivedDraft(ComDraftCreateResult derived) => new StandIn { DerivedDraft = derived };

        private object? Handle(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.TryGetSendableDraftState) when Draft != null:
                    ProxyArgs.SetOut(method, args, "error", null);
                    return Draft;

                case nameof(IOutlookSession.TrySaveOpenDraft) when Draft != null:
                    ProxyArgs.SetOut(method, args, "error", null);
                    return false; // no window shows it

                case nameof(IOutlookSession.TrySendDraft) when Draft != null:
                    SendRequests.Add(new SendRequest(
                        (string)ProxyArgs.Of(method, args, "entryIdHex")!,
                        (string?)ProxyArgs.Of(method, args, "storeId"),
                        (string)ProxyArgs.Of(method, args, "expectedContentHash")!,
                        (string?)ProxyArgs.Of(method, args, "sentOnBehalfOfName")));
                    if (SendRefusal == null)
                    {
                        throw new StandInStoppedTheSend();
                    }

                    ProxyArgs.SetOut(method, args, "error", SendRefusal);
                    return null;

                case nameof(IOutlookSession.TryCreateDerivedDraft) when DerivedDraft != null:
                    ProxyArgs.SetOut(method, args, "savedDraftEntryId", DerivedDraft.Draft.EntryId);
                    ProxyArgs.SetOut(method, args, "createdFolder", null);
                    ProxyArgs.SetOut(method, args, "error", null);
                    return DerivedDraft;

                default:
                    throw new InvalidOperationException(
                        "The stand-in session was asked for '" + method.Name + "', which this flow is not expected to need.");
            }
        }
    }
}
