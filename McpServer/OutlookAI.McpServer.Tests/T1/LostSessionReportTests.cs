// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A call whose Outlook went away under it is reported to the agent as a COM failure, whatever shape the loss
/// took (decided 2026-11-18). A COM disconnect, a session the exit watcher had already disposed, and one whose
/// COM object it had already separated are one event to <c>ComGateway</c>; the agent gets the same
/// <c>ComFailure</c> error, advice and outcome for each, for a read and a write alike. Until then the two
/// managed shapes reached the agent as "Cannot access a disposed object", with no advice and no outcome - the
/// shape stream E2's Exchange run hit on 2026-11-18. A draft that ends this way is told, in the draft tools' own
/// sentence, that Outlook went away (Q234 (b)); every other call keeps the bare failure as its message.
/// </summary>
public sealed class LostSessionReportTests
{
    private const int RpcDisconnected = unchecked((int)0x80010108);

    /// <summary>The draft tools' opening for an Outlook that went away under the draft (Q234 (b), the chat's wording of 2026-12-15).</summary>
    private const string OutlookWentAway = "Outlook went away (it crashed or was closed) while the draft was being made";

    public static TheoryData<string, string?> LostShapesAtEachKindOfCall()
    {
        TheoryData<string, string?> cases = new();
        foreach (string shape in new[] { "disposed", "separated" })
        {
            cases.Add(shape, null);
            cases.Add(shape, nameof(IOutlookSession.TryReadItem));
            cases.Add(shape, nameof(IOutlookSession.TrySendDraft));
            cases.Add(shape, nameof(IOutlookSession.TryCreateNewDraft));
            cases.Add(shape, nameof(IOutlookSession.TryCreateDerivedDraft));
        }

        return cases;
    }

    public static TheoryData<string, string, string> LostShapesWhileADraftIsMade()
    {
        TheoryData<string, string, string> cases = new();
        foreach (string operation in new[] { nameof(IOutlookSession.TryCreateNewDraft), nameof(IOutlookSession.TryCreateDerivedDraft) })
        {
            cases.Add("disposed", operation, "ObjectDisposedException 0x80131622");
            cases.Add("separated", operation, "InvalidComObjectException 0x80131527");
            cases.Add("disconnected", operation, "COMException 0x80010108");
        }

        return cases;
    }

    [Theory]
    [MemberData(nameof(LostShapesWhileADraftIsMade))]
    public async Task ADraftWhoseOutlookWentAway_IsToldSoInTheDraftToolsOwnSentence(string shape, string operation, string described)
    {
        // Q234 (b): a draft whose session the exit watcher had already let go fails here, before the draft tools' own
        // wording can reach it, and is told the same sentence they give (the chat's wording of 2026-12-15).
        JsonElement error = await ErrorOf(shape == "disconnected" ? new COMException("disconnected", RpcDisconnected) : Lost(shape), operation);

        Assert.Equal(OutlookWentAway + " (" + described + ").", error.GetProperty("message").GetString());
        Assert.Equal(MailService.DescribeOutlookWentAway(described), error.GetProperty("message").GetString());
        Assert.Equal("ComFailure", error.GetProperty("type").GetString());
        Assert.Equal(OutlookTools.ComFailureAdvice(operation), error.GetProperty("advice").GetString());
        Assert.Equal(MutationOutcome.Unknown, OutcomeOf(error));
    }

    [Fact]
    public async Task ADraftThatARunningOutlookRefused_KeepsItsBareFailure()
    {
        // E_FAIL comes from an Outlook that is still running: nothing went away, so nothing says it did.
        JsonElement error = await ErrorOf(new COMException("refused", unchecked((int)0x80004005)), nameof(IOutlookSession.TryCreateNewDraft));

        Assert.Equal("COMException 0x80004005", error.GetProperty("message").GetString());
        Assert.Equal(MutationOutcome.Unknown, OutcomeOf(error));
    }

    [Fact]
    public void OnlyTheTwoDraftMakingCalls_AreCountedAsMakingADraft()
    {
        Assert.True(ComSessionOperations.MakesADraft(nameof(IOutlookSession.TryCreateNewDraft)));
        Assert.True(ComSessionOperations.MakesADraft(nameof(IOutlookSession.TryCreateDerivedDraft)));
        Assert.False(ComSessionOperations.MakesADraft(nameof(IOutlookSession.TryUpdateDraft)));
        Assert.False(ComSessionOperations.MakesADraft(nameof(IOutlookSession.TrySendDraft)));
        Assert.False(ComSessionOperations.MakesADraft(nameof(IOutlookSession.TryReadItem)));
        Assert.False(ComSessionOperations.MakesADraft(null));
    }

    [Theory]
    [MemberData(nameof(LostShapesAtEachKindOfCall))]
    public async Task ALostSession_IsReportedExactlyAsACOMDisconnectIs(string shape, string? operation)
    {
        JsonElement lost = await ErrorOf(Lost(shape), operation);
        JsonElement disconnect = await ErrorOf(new COMException("disconnected", RpcDisconnected), operation);

        Assert.Equal("ComFailure", lost.GetProperty("type").GetString());
        Assert.Equal(disconnect.GetProperty("type").GetString(), lost.GetProperty("type").GetString());
        Assert.Equal(disconnect.GetProperty("advice").GetString(), lost.GetProperty("advice").GetString());
        Assert.Equal(OutcomeOf(disconnect), OutcomeOf(lost));
    }

    [Fact]
    public async Task ARead_ThatLostItsSession_IsUnchanged_AndToldToRetry()
    {
        JsonElement error = await ErrorOf(Lost("disposed"), nameof(IOutlookSession.TryReadItem));

        Assert.Equal(MutationOutcome.Unchanged, OutcomeOf(error));
        Assert.Equal(OutlookTools.ComFailureAdvice(nameof(IOutlookSession.TryReadItem)), error.GetProperty("advice").GetString());
        Assert.Equal("ObjectDisposedException 0x80131622", error.GetProperty("message").GetString());
    }

    [Fact]
    public async Task AWrite_ThatLostItsSession_StatesWhatTheInterruptionMayHaveDone_AndIsNotToldToRepeat()
    {
        JsonElement error = await ErrorOf(Lost("separated"), nameof(IOutlookSession.TrySendDraft));

        Assert.Equal(MutationOutcome.ForInterrupted(nameof(IOutlookSession.TrySendDraft)), OutcomeOf(error));
        Assert.NotEqual(MutationOutcome.Unchanged, OutcomeOf(error));
        Assert.Contains("do not simply repeat this call", error.GetProperty("advice").GetString(), StringComparison.Ordinal);
        Assert.Equal("InvalidComObjectException 0x80131527", error.GetProperty("message").GetString());
    }

    [Fact]
    public async Task ALostSession_BeforeAnyCallWasDispatched_StatesNoOutcome()
    {
        JsonElement error = await ErrorOf(Lost("disposed"), null);

        Assert.Null(OutcomeOf(error));
        Assert.Equal(OutlookTools.ComFailureAdvice(null), error.GetProperty("advice").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AFailureNoArmNames_StillSaysWhatBecameOfTheMail(bool overThePipe)
    {
        Exception failure = overThePipe
            ? new ComHostRemoteException("UnauthorizedAccessException", "No rights.")
            : new UnauthorizedAccessException("No rights.");

        JsonElement error = await ErrorOf(failure, nameof(IOutlookSession.TryCreateFolder));
        Assert.Equal("UnauthorizedAccessException", error.GetProperty("type").GetString());
        Assert.Equal(MutationOutcome.Unknown, OutcomeOf(error));

        Assert.Equal(MutationOutcome.Unchanged, OutcomeOf(await ErrorOf(failure, nameof(IOutlookSession.ListFolders))));
        Assert.Null(OutcomeOf(await ErrorOf(failure, null)));
    }

    [Fact]
    public async Task AReadAfterAChange_DoesNotHideTheChange()
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(CancellationToken.None, () =>
        {
            ComHostRequestContext.NoteOperation(nameof(IOutlookSession.TryCreateFolder));
            ComHostRequestContext.NoteOperation(nameof(IOutlookSession.GetStoreDetails));
            throw new COMException("gone", RpcDisconnected);
        });

        using JsonDocument parsed = JsonDocument.Parse(Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        Assert.Equal(MutationOutcome.Unknown, OutcomeOf(parsed.RootElement.GetProperty("error")));
    }

    [Fact]
    public void OnlyTheTwoLostSessionShapes_AreCounted()
    {
        Assert.True(OutlookTools.IsLostSession(new ObjectDisposedException("OutlookComSession")));
        Assert.True(OutlookTools.IsLostSession(new InvalidComObjectException("separated")));
        Assert.False(OutlookTools.IsLostSession(new InvalidOperationException("not a lost session")));
        Assert.False(OutlookTools.IsLostSession(new COMException("its own arm", RpcDisconnected)));
    }

    private static Exception Lost(string shape)
    {
        return shape == "disposed"
            ? new ObjectDisposedException("OutlookComSession")
            : new InvalidComObjectException("COM object that has been separated from its underlying RCW cannot be used.");
    }

    /// <summary>The error a tool returns when <paramref name="failure"/> ends it after <paramref name="operation"/> was dispatched.</summary>
    private static async Task<JsonElement> ErrorOf(Exception failure, string? operation)
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(CancellationToken.None, () =>
        {
            if (operation != null)
            {
                ComHostRequestContext.NoteOperation(operation);
            }

            throw failure;
        });

        Assert.True(result.IsError);
        string text = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        using JsonDocument payload = JsonDocument.Parse(text);
        return payload.RootElement.GetProperty("error").Clone();
    }

    private static string? OutcomeOf(JsonElement error)
    {
        return error.TryGetProperty("outcome", out JsonElement outcome) && outcome.ValueKind == JsonValueKind.String
            ? outcome.GetString()
            : null;
    }
}
