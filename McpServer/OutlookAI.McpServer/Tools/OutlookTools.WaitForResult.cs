using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// What a slow call says to the agent (question 265): the still_running answer, the tool that gives the
/// result, and the answer to a value it does not know. <see cref="RunningCalls"/> does the work.
/// <para>
/// The words, the five fields and the numbers are BrowserAI's too, agreed on 2026-12-28 because the maintainer
/// wants both programs to work the same. Only the sentences that name what is OutlookAI's own differ, so
/// change none of the rest here alone.
/// </para>
/// </summary>
public static partial class OutlookTools
{
    // Not Idempotent: the second time a result is asked for, it is gone (question 269).
    [McpServerTool(Name = RunningCalls.WaitTool, ReadOnly = true, Destructive = false, Idempotent = false, OpenWorld = false)]
    [Description("Gets the result of a call that answered still_running. Give the 'call' value from that answer. It returns "
        + "the call's own result as soon as it is ready, or still_running again after 45 seconds. A result can be fetched "
        + "once, within an hour after it is ready.")]
    public static async Task<CallToolResult> WaitForResult(
        [Description("The 'call' value from the still_running answer.")] string call,
        CancellationToken cancellationToken = default)
    {
        return await RunningCalls.Shared.WaitAsync(call.Trim(), cancellationToken) ?? UnknownCall();
    }

    /// <summary>
    /// The answer of a call that is still at work: an ordinary result, since nothing went wrong. The value
    /// comes before the advice that uses it.
    /// </summary>
    internal static CallToolResult StillRunning(string call, string tool, long runningSeconds)
    {
        return Success(JsonSerializer.Serialize(
            new
            {
                status = "still_running",
                call,
                tool,
                runningSeconds,
                advice = $"Nothing went wrong: {tool} is still running. Call {RunningCalls.WaitTool} with this 'call' to get its "
                    + $"result, which can be fetched once. It answers within {AnswerWithinSeconds} seconds too, so call it again while it says "
                    + $"still_running. Do not call {tool} again.",
            },
            Json));
    }

    /// <summary>
    /// The answer to a value nothing is held under: a mistyped one, one whose result was fetched, or one past
    /// its hour. It repeats no value and names no other call, because a value is a secret.
    /// </summary>
    internal static CallToolResult UnknownCall()
    {
        return Error(
            "InvalidArgument",
            "There is no result under that 'call'. A result can be fetched once, within an hour after it is ready, and OutlookAI "
                + "forgets all of them when it closes.",
            "It closes with this chat. To see what a call changed, read audit_log before you repeat one that changes something.");
    }

    private static string AnswerWithinSeconds { get; } =
        (ComOperationBudgets.AnswerWithinMs / 1000).ToString(CultureInfo.InvariantCulture);
}
