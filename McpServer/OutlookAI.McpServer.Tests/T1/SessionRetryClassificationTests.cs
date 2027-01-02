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
/// Which failed calls the COM host may run again on a rebuilt session: reads, and never a change.
/// <para>
/// One of the disconnects after which <c>ComGateway.Run</c> rebuilds the session is <c>RPC_S_CALL_FAILED</c> (0x800706BE), which
/// means that the call may or may not have been carried out. So a second run can be a second execution, and a mail that is
/// sent twice cannot be called back.
/// </para>
/// <para>
/// Two things are held: the table names every call of the contract exactly once, and the helper asks for what the table says.
/// </para>
/// </summary>
public sealed class SessionRetryClassificationTests
{
    [Fact]
    public void EveryOperationOnTheContract_IsClassifiedExactlyOnce()
    {
        // A method added to IOutlookSession fails here until somebody decides whether it may run twice.
        HashSet<string> contract = ContractOperations();
        HashSet<string> classified = new(
            ComSessionOperations.ReadOnlyOperations.Concat(ComSessionOperations.MutatingOperations),
            StringComparer.Ordinal);

        Assert.Empty(contract.Except(classified, StringComparer.Ordinal));
        Assert.Empty(classified.Except(contract, StringComparer.Ordinal));
        Assert.Empty(ComSessionOperations.ReadOnlyOperations.Intersect(
            ComSessionOperations.MutatingOperations, StringComparer.Ordinal));
    }

    [Fact]
    public void TheSendPath_IsNotRetryable_AndTheReadThatPrecedesItIs()
    {
        Assert.False(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TrySendDraft)));

        // The read before it changes nothing, so it may be asked again.
        Assert.True(ComSessionOperations.IsRetryable(nameof(IOutlookSession.TryGetSendableDraftState)));
    }

    [Theory]
    [InlineData(nameof(IOutlookSession.TryCreateNewDraft))]
    [InlineData(nameof(IOutlookSession.TryCreateDerivedDraft))]
    [InlineData(nameof(IOutlookSession.TryUpdateDraft))]
    [InlineData(nameof(IOutlookSession.TryDiscardDraft))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolder))]
    [InlineData(nameof(IOutlookSession.TrySaveAttachment))]
    public void EveryOperationThatLeavesSomethingBehind_IsNotRetryable(string operation)
    {
        // A second run would leave a second draft or a second file, or move a mail that is not where it was.
        Assert.False(ComSessionOperations.IsRetryable(operation));
    }

    /// <summary>
    /// When one call hangs and its COM host is ended, every other call in it fails too and is told why. A read is told that it may
    /// try again. A change was cut off at an unknown point: the mail may have gone out already, so "retry it" would be advice to
    /// send it twice.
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
        foreach (string? cause in new[] { null, "'TryUpdateDraft' had no answer within 300 s." })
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
        // The safe side: a read that nobody put on the list does not recover from a disconnect, but no change runs twice.
        Assert.False(ComSessionOperations.IsRetryable("SomeMethodAddedLater"));
        Assert.False(ComSessionOperations.IsRetryable(null));
    }

    [Fact]
    public void TheRebuild_MayNeverStartOutlook()
    {
        // Somebody who ends a hung Outlook by hand must not get it back at once, for a request whose caller may have left long ago.
        // The rebuild only attaches; the next request, through its own gate, may start Outlook.
        Assert.False(ComGateway.RebuildMayStartOutlook);
    }

    [Fact]
    public void TheRebuildsReconnect_WithNoOutlookRunning_RefusesBeforeAnyComCall()
    {
        // It needs a machine without Outlook, the build VM, so that the refusal is all it can meet: asked to attach only, the
        // connect refuses on the list of processes alone, before any request to Outlook, start lock or thread.
        Assert.False(ComGateway.IsOutlookRunning(), "this check needs a machine with no Outlook running - the build VM");
        using ComGateway gateway = new(allowStartingOutlook: true);

        OutlookUnavailableException refused = Assert.Throws<OutlookUnavailableException>(
            () => gateway.GetOrConnect(mayStartOutlook: ComGateway.RebuildMayStartOutlook));

        Assert.Contains("starting it was not allowed", refused.Message, StringComparison.Ordinal);
        Assert.False(ComGateway.IsOutlookRunning());
    }

    /// <summary>
    /// Windows does not hand an Outlook that runs as administrator to a program that does not. The change was then never made, and
    /// the answer says so and says why: "it may have been done" would leave the user to look for a mail that is not there.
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
    /// A crash raises no Quit event, and the call it strikes fails before the end of the process is noticed. Office LTSC 2021 was
    /// seen to crash while a reply-all was made. The change is not done again, and the same server goes on with the Outlook that
    /// runs next.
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

    /// <summary>
    /// outlook_health and its like ask how things are, and a person who closed Outlook does not want it back for that. Work with a
    /// limit, as the check of recent mail, may start it.
    /// </summary>
    [Fact]
    public void AQuestionWithALimit_StartsNoOutlook_AndWorkWithALimitMay()
    {
        List<bool> mayStart = new();
        foreach (bool works in new[] { false, true })
        {
            using ComGateway gateway = new(allowStartingOutlook: true, (may, _) =>
            {
                mayStart.Add(may);
                return SessionOn(new OutlookThatCanCrash("profile"));
            });
            Assert.Equal("profile", gateway.Run(session => session.GetProfileName(), 5_000, allowConnectFloor: works));
        }

        Assert.Equal(new[] { false, true }, mayStart);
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TheHelper_AsksForTheRebuildOnEveryRead_AndOnNoWrite_AndStartsNoOutlookForAQuestionThatMayNot(bool onlyWhileOutlookRuns)
    {
        // Every call of the contract runs as the helper runs it, on a session that fails as it does when Outlook is gone. What is
        // looked at is the recovery that was asked for, before the call ran.
        IOutlookSession failing = ComHostFaultInjection.FaultingSession.Create("com");
        RecordingGateway gateway = new RecordingGateway(failing);

        int reads = 0;
        int writes = 0;
        foreach (MethodInfo method in typeof(IOutlookSession).GetMethods())
        {
            gateway.Forget();

            _ = Assert.Throws<COMException>(() => ComHostServer.Run(gateway, method, DefaultArgumentsFor(method), onlyWhileOutlookRuns));

            bool retryable = ComSessionOperations.IsRetryable(method.Name);
            Assert.Equal(
                !retryable ? ComSessionRecovery.None : onlyWhileOutlookRuns ? ComSessionRecovery.WhileOutlookRuns : ComSessionRecovery.RebuildOnce,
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

        // Both halves ran: a table with one answer for all would satisfy every assertion above.
        Assert.Equal(ComSessionOperations.ReadOnlyOperations.Count, reads);
        Assert.Equal(ComSessionOperations.MutatingOperations.Count, writes);
    }

    // ------------------------------------------- the other retry: store by store, in one session

    // A caller can give an EntryID without the store it is in. The other stores are then tried, and only when the first answer was
    // that the item is not there. A reply that failed for another reason can have made a draft already, so going on would leave
    // one in every store, and the caller would learn none of their ids.

    [Fact]
    public void ABareEntryIdThatWasNotFound_IsLookedForInTheOtherStores()
    {
        Assert.True(MailService.ShouldSearchOtherStores(
            storeId: null, succeeded: false, error: MailService.ItemNotFoundToken));
    }

    [Fact]
    public void AFailureWithAnyOtherCause_StopsAtTheFirstAttempt()
    {
        // Each of these comes after the item was opened, so another try finds nothing and repeats the work: for a reply, it can leave
        // another draft.
        foreach (string? other in new[] { "AlreadySent", "NotInDraftsFolder", "COMException 0x80040111", "NoInspector", null })
        {
            Assert.False(MailService.ShouldSearchOtherStores(storeId: null, succeeded: false, error: other));
            Assert.False(MailService.KeepSearchingStores(succeeded: false, error: other));
        }
    }

    [Fact]
    public void AKnownStore_IsNeverSecondGuessed()
    {
        // The caller, or the cache of search hits, said where the item is. That it is not there is an answer.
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

    private static HashSet<string> ContractOperations()
    {
        return new HashSet<string>(
            typeof(IOutlookSession).GetMethods().Select(m => m.Name),
            StringComparer.Ordinal);
    }

    /// <summary>Arguments for a call that reads none of them: the stand-in session fails before it looks at anything.</summary>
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
