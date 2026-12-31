// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;

using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Supervision;
using ModelContextProtocol.Protocol;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The COM host may re-run a failed call against a rebuilt session. This pins WHICH calls,
/// and that the answer is decided by classification rather than by luck.
/// <para>
/// The hazard is specific. <c>ComGateway.Run</c>'s one-shot rebuild catches the
/// RPC_E_DISCONNECTED family, and that family contains <c>RPC_S_CALL_FAILED</c>
/// (0x800706BE) - the HRESULT whose documented meaning is that the call MAY OR MAY NOT have
/// executed. A re-run is therefore a possible second execution. On 2026-08-18 the wrapper
/// fix (<c>GatewayRoutingProxy</c>) made that rebuild reachable inside the COM host for the
/// first time, and <c>TrySendDraft</c> is on the same contract, reached the same way. Until
/// Q257 its confirm token was used up on the PARENT before the call was sent, so on a re-run
/// none of the send guards was still standing; the in-STA checks would now run again, but a
/// call that may already have sent is still never repeated for it. A duplicate send cannot
/// be recalled.
/// </para>
/// <para>
/// Two levels are pinned, because either alone would rot. The TABLE must cover the contract
/// exactly (so a method added later cannot slip through unclassified), and the ROUTING
/// PROXY must actually ask for what the table says (so a correct table cannot sit unread).
/// </para>
/// </summary>
public sealed class SessionRetryClassificationTests
{
    [Fact]
    public void EveryOperationOnTheContract_IsClassifiedExactlyOnce()
    {
        // THE GUARD. Adding a method to IOutlookSession fails here until someone decides
        // whether re-running it is safe. Read from the interface, never from a copy of it.
        HashSet<string> contract = ContractOperations();
        HashSet<string> classified = new(
            ComSessionOperations.ReadOnlyOperations.Concat(ComSessionOperations.MutatingOperations),
            StringComparer.Ordinal);

        Assert.Empty(contract.Except(classified, StringComparer.Ordinal));
        Assert.Empty(classified.Except(contract, StringComparer.Ordinal));
        Assert.Empty(ComSessionOperations.ReadOnlyOperations.Intersect(
            ComSessionOperations.MutatingOperations, StringComparer.Ordinal));

        // Counted, so a rename that swaps one name for another cannot pass unnoticed.
        Assert.Equal(contract.Count, ComSessionOperations.ReadOnlyOperations.Count
            + ComSessionOperations.MutatingOperations.Count);
    }

    [Fact]
    public void TheSendPath_IsNotRetryable_AndTheReadThatPrecedesItIs()
    {
        // The operation this whole classification exists for, named on its own so the intent
        // survives any future reshuffling of the sets.
        Assert.False(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TrySendDraft)));

        // Its sibling reads the draft and hashes it. Nothing is consumed, so a rebuilt
        // session may be asked the same question again.
        Assert.True(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TryGetSendableDraftState)));
    }

    [Theory]
    [InlineData(nameof(IOutlookSession.TryCreateNewDraft))]
    [InlineData(nameof(IOutlookSession.TryCreateDerivedDraft))]
    [InlineData(nameof(IOutlookSession.TryUpdateDraft))]
    [InlineData(nameof(IOutlookSession.TryDiscardDraft))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolder))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolderId))]
    [InlineData(nameof(IOutlookSession.TrySaveAttachment))]
    public void EveryOperationThatLeavesSomethingBehind_IsNotRetryable(string operation)
    {
        // Not just send: a re-run of any of these leaves a second draft, a second move
        // attempt against an item that is no longer where it was, or a second file on disk.
        Assert.False(ComSessionOperations.IsRetryable(operation));
    }

    /// <summary>
    /// The classification reaches the CALLER too, not only the retry decision.
    /// <para>
    /// When one request wedges and its COM host is reclaimed, every innocent sibling dies
    /// with the connection and is told why. That message used to end "This request itself
    /// was not at fault; retry it." for all of them alike - correct for a read, and
    /// actively dangerous for a mutation: the child was terminated at an unknown point, so
    /// a killed <c>TrySendDraft</c> may already have submitted the mail and a killed
    /// <c>TryUpdateDraft</c> may have applied part of its sequence. "Retry it" is then
    /// advice to send twice.
    /// </para>
    /// </summary>
    [Theory]
    [InlineData(nameof(IOutlookSession.SweepFoldersNewerThan), true)]
    [InlineData(nameof(IOutlookSession.TryReadItem), true)]
    [InlineData(nameof(IOutlookSession.TrySendDraft), false)]
    [InlineData(nameof(IOutlookSession.TryUpdateDraft), false)]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolder), false)]
    [InlineData("SomeMethodAddedLater", false)]
    public void AnInterruptedRequest_IsToldWhetherItIsSafeToRetry(string operation, bool retryable)
    {
        foreach (string? cause in new[] { null, "'TryUpdateDraft' exceeded its 300000 ms budget." })
        {
            string message = ComHostSupervisor.DescribeInterruption(operation, cause);

            Assert.Contains(operation, message, System.StringComparison.Ordinal);
            if (retryable)
            {
                Assert.Contains("retrying it is safe", message, System.StringComparison.Ordinal);
                Assert.DoesNotContain("UNKNOWN", message, System.StringComparison.Ordinal);
            }
            else
            {
                Assert.Contains("UNKNOWN", message, System.StringComparison.Ordinal);
                Assert.DoesNotContain("retrying it is safe", message, System.StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void AnOperationNobodyClassified_IsTreatedAsMutating()
    {
        // Fail-closed. If the guard above is ever bypassed, the cost is a read that stopped
        // recovering from a disconnect - never a write that started duplicating itself.
        Assert.False(ComSessionOperations.IsRetryable("SomeMethodAddedLater"));
        Assert.False(ComSessionOperations.IsRetryable(null));
        Assert.False(ComSessionOperations.IsClassified("SomeMethodAddedLater"));
    }

    [Fact]
    public void TheRebuild_MayNeverStartOutlook()
    {
        // Q179 (c), decided by the maintainer 2026-11-18. On 2026-11-15 a hung Outlook was ended by hand,
        // the read stuck inside it failed with a disconnect, and the rebuild started Outlook again 67 ms
        // later, for a request whose client had left twelve minutes before. The rebuild attaches; only the
        // next request, through its own gate, may start Outlook (Q150 (a): "on the next call").
        Assert.False(ComGateway.RebuildMayStartOutlook);
    }

    [Fact]
    public void TheRebuildsReconnect_WithNoOutlookRunning_RefusesBeforeAnyComCall()
    {
        // Run where no Outlook exists - the build VM - so the refusal is the only thing it can meet. Asked
        // to attach only, the connect refuses on the process list alone: no Outlook.Application request, no
        // start lock, no thread.
        Assert.False(ComGateway.IsOutlookRunning(), "this check needs a machine with no Outlook running - the build VM");
        using ComGateway gateway = new(allowStartingOutlook: true);

        OutlookUnavailableException refused = Assert.Throws<OutlookUnavailableException>(
            () => gateway.GetOrConnect(mayStartOutlook: ComGateway.RebuildMayStartOutlook));

        Assert.Contains("starting it was not allowed", refused.Message, StringComparison.Ordinal);
        Assert.False(ComGateway.IsOutlookRunning());
    }

    /// <summary>
    /// Outlook that runs as administrator is not handed to a program that does not, and the change that needed it was answered
    /// with "it may have been done", and no word of why.
    /// </summary>
    [Fact]
    public async Task AChangeThatGotNoConnection_ChangedNothing_AndSaysWhatStandsBetweenTheTwo()
    {
        using ComGateway gateway = new(
            allowStartingOutlook: true, (_, _) => throw new COMException("Server execution failed", unchecked((int)0x80080005)));

        CallToolResult result = await OutlookTools.GuardAsync(
            CancellationToken.None, () => gateway.Run(session => session.TryDiscardDraft("draft", "store", out _)));

        Assert.Equal(true, result.IsError);
        string answer = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        Assert.Contains("\"type\":\"OutlookUnavailable\"", answer, StringComparison.Ordinal);
        Assert.Contains("\"outcome\":\"" + MutationOutcome.Unchanged + "\"", answer, StringComparison.Ordinal);
        Assert.Contains("0x80080005", answer, StringComparison.Ordinal);
        Assert.Contains(OutlookNextSteps.NotAsAdministrator, answer, StringComparison.Ordinal);
    }

    /// <summary>
    /// A crash raises no Quit event, and the end of the process is heard later than the call it struck fails. Office LTSC 2021
    /// crashed while a reply-all was being made (2026-12-30), and the same server went on with the Outlook that ran next.
    /// </summary>
    [Fact]
    public void WhenOutlookCrashesUnderAChange_ItIsNotDoneAgain_AndTheNextCallsGetTheOutlookThatRunsNow()
    {
        OutlookThatCanCrash[] outlooks = [new("first"), new("second"), new("third")];
        int connected = 0;
        using ComGateway gateway = new(allowStartingOutlook: true, (_, _) => SessionOn(outlooks[connected++]));

        int changes = 0;
        COMException crash = Assert.Throws<COMException>(() => gateway.Run(session =>
        {
            changes++;
            outlooks[0].Crashed = true;
            return ProfileOf(session);
        }));
        Assert.True(ComGateway.IsDisconnectException(crash));
        Assert.Equal(1, changes);
        Assert.Equal("second", gateway.Run(ProfileOf));

        outlooks[1].Crashed = true; // while nothing is asked of it
        Assert.False(gateway.ProbeConnected());
        Assert.Equal("third", gateway.Run(ProfileOf));
        Assert.Equal(3, connected);
    }

    private static string ProfileOf(IOutlookSession session) => ((OutlookComSession)session).GetProfileName();

    /// <summary>A session as a connection leaves it, on an Outlook that is not there: only what is asked of it is made up.</summary>
    private static OutlookComSession SessionOn(OutlookThatCanCrash outlook)
    {
        const BindingFlags its = BindingFlags.Instance | BindingFlags.NonPublic;
        OutlookComSession session = (OutlookComSession)typeof(OutlookComSession)
            .GetConstructor(its, [typeof(PumpedStaRunner), typeof(bool)])!.Invoke([new PumpedStaRunner("T1.Sta"), false]);
        typeof(OutlookComSession).GetField("_namespace", its)!.SetValue(session, outlook);
        return session;
    }

    /// <summary>What a session reads its liveness from (Outlook's NameSpace). Public, because the session binds to it late.</summary>
    public sealed class OutlookThatCanCrash(string profile)
    {
        internal bool Crashed { get; set; }

        public string CurrentProfileName =>
            Crashed ? throw new COMException("The RPC server is unavailable.", unchecked((int)0x800706BA)) : profile;
    }

    [Fact]
    public void TheRoutingProxy_AsksForTheRebuildOnEveryRead_AndOnNoWrite()
    {
        // The table read at the one place that can act on it. Every contract method is
        // driven through the real proxy against a session that fails the way a lost Outlook
        // does; what is asserted is the recovery the proxy requested BEFORE the call ran.
        IOutlookSession failing = ComHostFaultInjection.FaultingSession.Create("com");
        RecordingGateway gateway = new RecordingGateway(failing);
        IOutlookSession proxy = GatewayRoutingProxy.Create(gateway);

        int reads = 0;
        int writes = 0;
        foreach (MethodInfo method in typeof(IOutlookSession).GetMethods())
        {
            gateway.Forget();

            TargetInvocationException thrown = Assert.Throws<TargetInvocationException>(
                () => method.Invoke(proxy, DefaultArgumentsFor(method)));
            _ = Assert.IsType<COMException>(thrown.InnerException);

            bool retryable = ComSessionOperations.IsRetryable(method.Name);
            Assert.Equal(
                !retryable ? ComSessionRecovery.None
                    : method.Name == nameof(IOutlookSession.ReadFolderRows) ? ComSessionRecovery.WhileOutlookRuns : ComSessionRecovery.RebuildOnce,
                gateway.RequestedRecovery);

            if (retryable)
            {
                reads++;
            }
            else
            {
                writes++;
            }
        }

        // Both halves were actually exercised - a classification that silently collapsed to
        // one answer would otherwise satisfy every assertion above.
        Assert.Equal(ComSessionOperations.ReadOnlyOperations.Count, reads);
        Assert.Equal(ComSessionOperations.MutatingOperations.Count, writes);
    }

    // ------------------------------------------- the OTHER retry: store by store, in one session

    // A different question from the one above, and it had drifted in both directions at
    // once. This is not the disconnect rebuild; it is the loop that answers "the caller gave
    // a bare EntryID and we do not know which store it lives in". reply/replyall/forward
    // retried on ANY failure, so a compose or Save error fanned out across every store -
    // and creating a derived draft is not idempotent, so a run that still ended in failure
    // could leave one orphaned draft per store, none of whose ids the caller ever learns.
    // update_draft and discard_draft asked for the "ItemNotFound" token, which their COM
    // layer never set - so their loop was dead code and a draft in a non-default store came
    // back as an opaque "COMException 0x..." instead of being found.

    [Fact]
    public void ABareEntryIdThatWasNotFound_IsLookedForInTheOtherStores()
    {
        Assert.True(MailService.ShouldSearchOtherStores(
            storeId: null, succeeded: false, error: MailService.ItemNotFoundToken));
    }

    [Fact]
    public void AFailureWithAnyOtherCause_StopsAtTheFirstAttempt()
    {
        // The tightening. Every one of these happens AFTER the item was opened, so a second
        // attempt would repeat work rather than find something - and for a derived draft
        // that work leaves a mail behind.
        foreach (string? other in new[] { "AlreadySent", "NotInDraftsFolder", "COMException 0x80040111", "NoInspector", null })
        {
            Assert.False(MailService.ShouldSearchOtherStores(storeId: null, succeeded: false, error: other));
            Assert.False(MailService.KeepSearchingStores(succeeded: false, error: other));
        }
    }

    [Fact]
    public void AKnownStore_IsNeverSecondGuessed()
    {
        // The caller (or the hit cache) already said where the item lives. Not finding it
        // there is an answer, not a reason to go looking elsewhere.
        Assert.False(MailService.ShouldSearchOtherStores(
            storeId: "store-id", succeeded: false, error: MailService.ItemNotFoundToken));
    }

    [Fact]
    public void ASuccessEndsTheSearch_Immediately()
    {
        Assert.False(MailService.ShouldSearchOtherStores(
            storeId: null, succeeded: true, error: null));
        Assert.False(MailService.KeepSearchingStores(succeeded: true, error: null));
        Assert.True(MailService.KeepSearchingStores(succeeded: false, error: MailService.ItemNotFoundToken));
    }

    [Fact]
    public void TheTokenIsSpeltExactlyAsTheComLayerSetsIt()
    {
        // The two halves of this rule live in different assemblies and are joined by a
        // string. That is how update_draft's retry came to be unreachable for as long as it
        // was: nothing failed, nothing warned, the loop simply never ran.
        Assert.Equal("ItemNotFound", MailService.ItemNotFoundToken);
    }

    private static HashSet<string> ContractOperations()
    {
        return new HashSet<string>(
            typeof(IOutlookSession).GetMethods().Select(m => m.Name),
            StringComparer.Ordinal);
    }

    /// <summary>
    /// Placeholder arguments for a reflective call. Nothing reads them - the stand-in
    /// session fails before it looks at anything - so the values only have to be legal.
    /// </summary>
    private static object?[] DefaultArgumentsFor(MethodInfo method)
    {
        ParameterInfo[] parameters = method.GetParameters();
        object?[] args = new object?[parameters.Length];
        for (int i = 0; i < parameters.Length; i++)
        {
            Type type = parameters[i].ParameterType;
            if (type.IsByRef)
            {
                type = type.GetElementType()!;
            }

            args[i] = type.IsValueType ? Activator.CreateInstance(type) : null;
        }

        return args;
    }
}
