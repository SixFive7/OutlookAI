// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a tool answers while OutlookAI's setup runs and Outlook is closed (D17): that OutlookAI is being updated, and to
/// try again when setup has finished.
/// <para>
/// THE DEFECT THIS PINS. Setup closes Outlook, and nothing may start it until setup is done. The COM host refused to, but
/// the gate in front of it never asked: it answered "Nothing is wrong ... is being started", again and again, for as long
/// as setup ran.
/// </para>
/// </summary>
public sealed class SetupRunningTests
{
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30";

    [Fact]
    public async Task ATool_SaysOutlookAiIsBeingUpdated_AndStartsNothing()
    {
        ComHostSupervisor supervisor = new(
            allowStartingOutlook: true, forcedLiveness: OutlookLivenessState.NotRunning, setupIsRunning: () => true);
        using RemoteComGateway gateway = new(supervisor);

        // Twice: the second call used to find a start "attempted moments ago" and say it was starting up.
        for (int call = 1; call <= 2; call++)
        {
            CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => gateway.Run(s => s.GetAccounts()));

            Assert.Equal(true, result.IsError);
            string answer = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
            Assert.Contains("\"type\":\"OutlookUnavailable\"", answer, StringComparison.Ordinal);
            Assert.Contains("\"outcome\":\"" + MutationOutcome.Unchanged + "\"", answer, StringComparison.Ordinal);
            Assert.Contains(OutlookComSession.BeingUpdatedMessage, answer, StringComparison.Ordinal);
            Assert.Contains("Retry after setup has finished", answer, StringComparison.Ordinal);
            Assert.Contains("\"retryAfterSeconds\":30", answer, StringComparison.Ordinal);
            Assert.DoesNotContain(OutlookNextSteps.StartIt, answer, StringComparison.Ordinal);
            Assert.DoesNotContain("being started", answer, StringComparison.Ordinal);
            Assert.Null(supervisor.ChildProcessId);
        }
    }

    [Fact]
    public async Task AnOutlookThatIsNotToBeStarted_IsForTheUserToStart_AndNothingIsSaidOfSetup()
    {
        // Every closed Outlook was answered with the advice for setup: to wait for something that was not going on.
        ComHostSupervisor supervisor = new(
            allowStartingOutlook: false, forcedLiveness: OutlookLivenessState.NotRunning, setupIsRunning: () => false);
        using RemoteComGateway gateway = new(supervisor);

        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => gateway.Run(s => s.GetAccounts()));

        string answer = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        Assert.Contains("\"type\":\"OutlookUnavailable\"", answer, StringComparison.Ordinal);
        Assert.Contains(OutlookComSession.MayNotStartMessage, answer, StringComparison.Ordinal);
        Assert.Contains(OutlookNextSteps.StartIt, answer, StringComparison.Ordinal);
        Assert.DoesNotContain("setup", answer, StringComparison.Ordinal);
        Assert.DoesNotContain("retryAfterSeconds", answer, StringComparison.Ordinal);
        Assert.Null(supervisor.ChildProcessId);
    }

    [Fact]
    public void TheSentence_SaysWhatIsGoingOnAndWhatToDo()
    {
        Assert.StartsWith("OutlookAI is being updated", OutlookComSession.BeingUpdatedMessage, StringComparison.Ordinal);
        Assert.EndsWith("Try again when setup has finished.", OutlookComSession.BeingUpdatedMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void ABatchOfMoves_KeepsWhatItMoved_WhenSetupBeginsBetweenTwoMails()
    {
        using MailService service = new(new DirectGateway(MovesUntilSetupBegins(moves: 1)));

        MoveMailOutcome outcome = service.MoveMail(
            new[] { DraftId, DraftId.Replace("AB01", "AB02", StringComparison.Ordinal) }, TestFolders.FolderId("Work", "Archive"));

        Assert.Equal(1, outcome.Moved);
        Assert.True(outcome.Items[0].Ok, outcome.Items[0].Error);
        Assert.False(outcome.Items[1].Ok);
        Assert.Equal(OutlookComSession.BeingUpdatedMessage, outcome.Items[1].Error);
        Assert.Equal(MutationOutcome.Unchanged, outcome.Items[1].Outcome);
    }

    [Fact]
    public void ABatchOfMoves_WithNothingMovedYet_IsRefusedAsAWhole()
    {
        using MailService service = new(new DirectGateway(MovesUntilSetupBegins(moves: 0)));

        _ = Assert.Throws<OutlookUnavailableException>(
            () => service.MoveMail(new[] { DraftId }, TestFolders.FolderId("Work", "Archive")));
    }

    [Fact]
    public void UpdateDraft_SaysNothingWasSent_NotThatItsOutcomeIsUnknown()
    {
        using MailService service = new(new DirectGateway(ForwardingSession.Create((_, _) => null, defaultsForTheRest: true)) { Down = true });

        _ = Assert.Throws<OutlookUnavailableException>(() => service.UpdateDraft(DraftId, subject: "New subject"));
    }

    /// <summary>A session that makes <paramref name="moves"/> moves and then refuses as the gate does.</summary>
    private static IOutlookSession MovesUntilSetupBegins(int moves)
    {
        int made = 0;
        return ForwardingSession.Create(Answer, defaultsForTheRest: true);

        object? Answer(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryMoveItemToFolderId):
                case nameof(IOutlookSession.TryMoveItemToFolder):
                    if (made++ >= moves)
                    {
                        throw new OutlookUnavailableException(OutlookComSession.BeingUpdatedMessage);
                    }

                    string id = (string)args![0]!;
                    return new ComMoveItemResult(id, id, "Work", "Inbox", "Archive", Array.Empty<string>());
                default:
                    return null;
            }
        }
    }
}
