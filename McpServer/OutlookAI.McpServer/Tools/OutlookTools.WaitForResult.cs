// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
                    + $"result, which can be fetched once. It answers usually within {AnswerWithinSeconds} seconds, so call it again while it "
                    + $"says still_running. Do not call {tool} again.",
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

    /// <summary>What the answer to a repeat says of the result it gives. BrowserAI says it in the same words.</summary>
    private const string EarlierCall =
        "The same call was still running from before: this is its result, and nothing ran twice. Send it once more to run it anew.";

    /// <summary>
    /// The result of an earlier call, for a repeat that joined it. The sentence that says so is the first field of
    /// the result, because an app may show an agent only an answer's first text, or only its structured copy. It goes on
    /// with when the result was made, because it is kept for up to an hour: <paramref name="madeUtc"/>, and of a call that
    /// only reads (<paramref name="isRead"/>) that what came later, new mail for one, is not in it.
    /// </summary>
    internal static CallToolResult OfAnEarlierCall(CallToolResult result, DateTimeOffset madeUtc, bool isRead)
    {
        string earlierCall = EarlierCall + " It was made at " + madeUtc.ToString("yyyy-MM-ddTHH:mm:ss'Z'", CultureInfo.InvariantCulture)
            + (isRead ? ", and what came in or changed after that is not in it." : ".");
        if (result.Content is not [TextContentBlock { Text: ['{', '"', ..] text }, ..])
        {
            return new CallToolResult { IsError = result.IsError, Content = [new TextContentBlock { Text = earlierCall }, .. result.Content] };
        }

        const string field = "{\"earlierCall\":";
        if (text.StartsWith(field, StringComparison.Ordinal))
        {
            // A repeat of a repeat.
            return result;
        }

        string noted = field + JsonSerializer.Serialize(earlierCall, Json) + "," + text[1..];
        return new CallToolResult
        {
            IsError = result.IsError,
            Content = [new TextContentBlock { Text = noted }, .. result.Content.Skip(1)],
            StructuredContent = result.StructuredContent == null ? null : JsonSerializer.Deserialize<JsonElement>(noted),
        };
    }

    /// <summary>
    /// The answer to the value of a change that was told to stop before that value was given out: its first caller
    /// had left, and one that joined it was told that it still runs. A batch of moves can end half way so.
    /// </summary>
    internal static CallToolResult StoppedCall()
    {
        return Error(
            "Cancelled",
            "The call was stopped before it was done, because the request that started it was cancelled. What it had done by then stays done.",
            "Read audit_log to see what it changed, then make the call again for the rest.",
            outcome: MutationOutcome.Unknown);
    }

    private static string AnswerWithinSeconds { get; } =
        (ComOperationBudgets.AnswerWithinMs / 1000).ToString(CultureInfo.InvariantCulture);
}
