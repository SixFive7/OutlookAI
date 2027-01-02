// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Frozen;
using System.Globalization;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// Every tool answers within <see cref="ComOperationBudgets.AnswerWithinMs"/>, however long its work takes. A call that
/// is not done by then answers "still_running" with a value to ask by; its work goes on, and <c>wait_for_result</c>
/// gives the tool's own result. The contract with BrowserAI, word for word, is in <c>McpServer/README.md</c>.
/// <para>
/// Why: the apps give up on a slow call, each at its own limit - DeepSeek Harness after 60 s, Codex after 300 s - and
/// then the answer is lost while the work goes on. BrowserAI does the same with the same words and numbers, so that an
/// agent meets one way in both.
/// </para>
/// <para>
/// It stands in one place around every tool: a call-tool filter (<see cref="ServerHost"/>). It knows the tool's name
/// and its arguments, which the tools' own <c>GuardAsync</c> does not, and both are needed to see that a call is a
/// repeat. A new tool is covered without a line of its own.
/// </para>
/// <para>
/// The same call again means the same tool and the same arguments, a page and a length among them, since they decide
/// what the answer holds. After a still_running answer it joins the first: while that one runs, and also when it has
/// ended, its result was not fetched and no other call came in after the first one did, since that may have changed
/// what the first had read. The answer says so (<see cref="OutlookTools.OfAnEarlierCall"/>). Two equal calls that do
/// not follow a still_running answer both run, because both can be meant.
/// </para>
/// <para>
/// The code of a call held back once (<see cref="HeldBackOnce"/>) is an argument like any other. So the repeat that
/// brings it is another call than the one that was held back, and never gets that one's warning for its result; and the
/// repeat itself, when it is slow and sent again, joins itself.
/// </para>
/// <para>
/// An app that sends a call again by itself, after it gave up on the first, must not make two drafts or two moves of
/// one. The strictest app gives up after <see cref="ComOperationBudgets.StrictestClientLimitMs"/>, and by then every
/// call has had its still_running answer, so what it sends again joins. One that gives up sooner cancels the first: a
/// change whose caller went away without an answer gives the repeat its result, once, whatever came in since. The
/// cancel and the repeat can come in at the same moment, in either order. So of two equal changes the second begins
/// when the first is over, which takes no longer, as Outlook does one thing at a time; when the first one's caller
/// turns out to have gone, the second is its repeat. Over means that its work has ended and that its request has taken
/// the result or left without it, because the work can end before the server has seen the cancel.
/// </para>
/// <para>
/// A tool that only shows something (<see cref="Shows"/>) joins one that still runs too, and does its work again when
/// that has ended: the window it opened may be closed since, and to show it twice changes nothing.
/// </para>
/// <para>
/// Kept in memory only, because a result holds mail text, are the result of a call that answered still_running, and
/// that of a change whose caller went away while Outlook was at work on it. A result can be fetched once: it is let go
/// when it is handed over, which means given to a request that was still open, and at the latest <see cref="KeptFor"/>
/// after it was ready. Every other result goes with its own answer.
/// </para>
/// <para>
/// The value an agent asks by is a secret, 128 random bits: whoever has it gets the result. It stands in the answer to
/// the caller and nowhere else - in no error, no log and no audit line. Every caller that joined a call gets a value of
/// its own and fetches the result once by it, since the first of two agents would otherwise take it from the second;
/// the result goes with the last value. Requests that wait on one value at the same moment all get it.
/// </para>
/// <para>
/// When the caller goes (an Esc, or the app's own limit), the work is told to stop once nobody waits for it and nobody
/// was given a value to ask by. It stops at its next step. What Outlook is already working on runs to its end or its
/// deadline, and other calls wait for that. A change waits for its answer, a read does not
/// (<c>ComHostSupervisor.InvokeAsync</c>). The end of the server is the same for every call at once, and waits
/// <see cref="EndsWithin"/> for the change Outlook has (<see cref="EndAsync"/>).
/// </para>
/// </summary>
internal sealed class RunningCalls
{
    /// <summary>
    /// The longest a finished result is kept. The words "within an hour" stand in two texts
    /// (<c>OutlookTools.WaitForResult.cs</c>), and T1 holds them together.
    /// </summary>
    internal static readonly TimeSpan KeptFor = TimeSpan.FromHours(1);

    /// <summary>
    /// The longest the server stays at its end for a change that Outlook is at work on. A draft or a move takes 1 to 14
    /// s,by measurement.
    /// </summary>
    internal static readonly TimeSpan EndsWithin = TimeSpan.FromSeconds(10);

    /// <summary>
    /// Environment override for <see cref="ComOperationBudgets.AnswerWithinMs"/>, in milliseconds. For the
    /// tests, which could otherwise see a still_running answer only by waiting 45 s for each. Unset in production.
    /// </summary>
    internal const string AnswerWithinVariable = "OUTLOOKAI_ANSWER_WITHIN_MS";

    /// <summary>The tool that gives a running call's result. It is never wrapped in a running call itself.</summary>
    internal const string WaitTool = "wait_for_result";

    /// <summary>
    /// The tools that change nothing, so that running one again costs time and no more. Every other tool counts
    /// as a change, a new one too until it is added here: T1 holds the list to the pinned classification of all tools.
    /// </summary>
    internal static readonly FrozenSet<string> Reads = FrozenSet.Create(
        StringComparer.Ordinal,
        "search", "thread", "read", "list_accounts", "list_folders", "find_folder", "list_signatures", "outlook_health", "audit_log",
        "list_contacts", "read_contacts");

    /// <summary>The tools that only put something on the screen: what a second call wants is that it stands there again.</summary>
    internal static readonly FrozenSet<string> Shows = FrozenSet.Create(
        StringComparer.Ordinal, "open_in_outlook", "goto_folder", "show_search_results");

    /// <summary>The one of this server process.</summary>
    internal static RunningCalls Shared { get; } = new(ConfiguredAnswerWithin(), KeptFor, TimeProvider.System);

    private readonly Lock _lock = new();

    // At work, or ended with a result that nobody was given yet.
    private readonly List<Call> _calls = [];
    private readonly Dictionary<string, (Call Call, bool Joined)> _byValue = new(StringComparer.Ordinal);
    private readonly TimeSpan _answerWithin;
    private readonly TimeSpan _keptFor;
    private readonly TimeProvider _time;

    internal RunningCalls(TimeSpan answerWithin, TimeSpan keptFor, TimeProvider time)
    {
        _answerWithin = answerWithin;
        _keptFor = keptFor;
        _time = time;
    }

    /// <summary>How many calls and values are held at this moment. For the tests.</summary>
    internal (int Calls, int Values) Held
    {
        get
        {
            lock (_lock)
            {
                return (_calls.Count, _byValue.Count);
            }
        }
    }

    /// <summary>The call-tool filter (registered in <see cref="ServerHost"/>).</summary>
    internal McpRequestHandler<CallToolRequestParams, CallToolResult> Filter(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next)
    {
        return async (context, cancellationToken) =>
        {
            string? tool = context.Params?.Name;
            return tool == null || tool == WaitTool
                ? await next(context, cancellationToken).ConfigureAwait(false)
                : await AnswerAsync(tool, context.Params!.Arguments, token => next(context, token), cancellationToken).ConfigureAwait(false);
        };
    }

    /// <summary>
    /// Answers one call of <paramref name="tool"/>: with <paramref name="work"/>'s own result, or with
    /// still_running and a value to ask by when that takes longer than an answer may. <paramref name="work"/> is not
    /// started when this is the repeat of a call that has the answer or is about to.
    /// </summary>
    internal async ValueTask<CallToolResult> AnswerAsync(
        string tool,
        IDictionary<string, JsonElement>? arguments,
        Func<CancellationToken, ValueTask<CallToolResult>> work,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var served = new ServedCall();
        string key = KeyOf(tool, arguments);
        using var answered = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        Task clock = Task.Delay(_answerWithin, _time, answered.Token);
        while (true)
        {
            Call? call;
            bool joined;
            lock (_lock)
            {
                foreach (Call other in _calls.Where(one => one.Key != key))
                {
                    other.CallerWentOn = true;
                }

                call = _calls.Find(one => one.Key == key && one.TakesRepeats);
                joined = call != null;
                if (call == null)
                {
                    call = new Call(tool, key, _time.GetTimestamp(), served);
                    Call[] before = call.IsRead ? [] : [.. _calls.Where(one => one.Key == key && !one.IsOver)];
                    _calls.Add(call);

                    // Off this thread, since the work may do something before its first wait - and not at all once
                    // its caller has gone, because the request it belongs to is then over.
                    CancellationToken stop = call.Stop.Token;
                    Call started = call;
                    call.Work = Task.Run(() => TimedAsync(started, WorkAsync(served, before, work, stop)), stop);
                }

                call.Waiting++;
            }

            CallToolResult? answer = await WaitForAsync(call, null, joined, clock, cancellationToken).ConfigureAwait(false);
            if (answer != null)
            {
                await answered.CancelAsync().ConfigureAwait(false);
                return answer;
            }

            // It joined a call that its own caller had told to stop, and that stopped before it was done.
        }
    }

    /// <summary>
    /// The <c>wait_for_result</c> tool: the result of the call that answered with <paramref name="value"/>,
    /// still_running when it is not there in time, or null when nothing is held under it.
    /// </summary>
    internal async Task<CallToolResult?> WaitAsync(string value, CancellationToken cancellationToken)
    {
        Call call;
        bool joined;
        lock (_lock)
        {
            if (!_byValue.TryGetValue(value, out (Call Call, bool Joined) held))
            {
                return null;
            }

            (call, joined) = held;
            call.Waiting++;
        }

        using var answered = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        CallToolResult? answer = await WaitForAsync(
            call, value, joined, Task.Delay(_answerWithin, _time, answered.Token), cancellationToken).ConfigureAwait(false);
        await answered.CancelAsync().ConfigureAwait(false);

        // Not started again, as a call that joined it is: the request this value came from is over.
        return answer ?? OutlookTools.StoppedCall();
    }

    /// <summary>
    /// The server ends. Every call is told to stop, and a change that Outlook has already is waited for, up to
    /// <paramref name="atMost"/>: it is then registered and has its line in the audit log.
    /// </summary>
    internal async Task EndAsync(TimeSpan atMost)
    {
        Task changes;
        lock (_lock)
        {
            // A change at work is always here: only its result, handed over, takes it out.
            changes = Task.WhenAll(_calls.Where(call => !call.IsRead).Select(call => call.Work));
            foreach (Call call in _calls)
            {
                _ = call.Stop.CancelAsync();
            }
        }

        using var ended = new CancellationTokenSource();
        await Task.WhenAny(changes, Task.Delay(atMost, _time, ended.Token)).ConfigureAwait(false);
        await ended.CancelAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// What makes two calls the same one: the tool, and its arguments whatever their order, a null being the
    /// same as an argument that was left out.
    /// </summary>
    internal static string KeyOf(string tool, IDictionary<string, JsonElement>? arguments)
    {
        var key = new StringBuilder(tool);
        foreach ((string name, JsonElement value) in (arguments ?? new Dictionary<string, JsonElement>())
            .Where(argument => argument.Value.ValueKind is not (JsonValueKind.Null or JsonValueKind.Undefined))
            .OrderBy(argument => argument.Key, StringComparer.Ordinal))
        {
            // A line break cannot stand in either half: a tool's argument names have none, and JSON text escapes it.
            key.Append('\n').Append(name).Append('=').Append(Ordered(value));
        }

        return key.ToString();
    }

    /// <summary>The value as JSON, with the members of every object in it in the order of their names, as no tool goes by their order.</summary>
    private static string Ordered(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.Object => "{" + string.Join(',', value.EnumerateObject()
            .OrderBy(member => member.Name, StringComparer.Ordinal)
            .Select(member => JsonSerializer.Serialize(member.Name) + ":" + Ordered(member.Value))) + "}",
        JsonValueKind.Array => "[" + string.Join(',', value.EnumerateArray().Select(Ordered)) + "]",
        _ => JsonSerializer.Serialize(value),
    };

    /// <summary>
    /// Waits for <paramref name="call"/>, of which this is one <see cref="Call.Waiting"/>, by the
    /// <paramref name="value"/> its caller was given before, if any. <paramref name="joined"/>: that caller sent the call
    /// again. Null: it was stopped before it was done, and has no result.
    /// </summary>
    private async Task<CallToolResult?> WaitForAsync(Call call, string? value, bool joined, Task clock, CancellationToken cancellationToken)
    {
        await Task.WhenAny(call.Work, clock).ConfigureAwait(false);
        lock (_lock)
        {
            call.Waiting--;

            // The first to come here is the request that made the call: nobody joins it before.
            call.FirstRequestIsOver.TrySetResult();

            // Asked first, also when the work is done: nobody receives an answer to a request that was cancelled.
            if (cancellationToken.IsCancellationRequested)
            {
                LeftAlone(call);
                cancellationToken.ThrowIfCancellationRequested();
            }

            if (!call.Work.IsCompleted)
            {
                if (value == null)
                {
                    value = Hex.NewCode();
                    _byValue.Add(value, (call, joined));
                    call.Values.Add(value);
                    Keep(call);
                }

                call.SaidStillRunning = true;
                return OutlookTools.StillRunning(value, call.Tool, (long)_time.GetElapsedTime(call.StartedAt).TotalSeconds);
            }

            // Handed over: from here this caller gets it no second time, and the same call does its work anew.
            if (value != null && call.Values.Remove(value))
            {
                _byValue.Remove(value);
            }

            GiveToNoRepeat(call);
            if (WasStopped(call))
            {
                return null;
            }

            call.Served.Answered();
        }

        CallToolResult result = await call.Work.ConfigureAwait(false);
        return joined ? OutlookTools.OfAnEarlierCall(result, call.EndedAt, call.IsRead) : result;
    }

    /// <summary>Notes when the work of a call was done, before anybody can have its result.</summary>
    private async Task<CallToolResult> TimedAsync(Call call, Task<CallToolResult> work)
    {
        CallToolResult result = await work.ConfigureAwait(false);
        call.EndedAt = _time.GetUtcNow();
        return result;
    }

    /// <summary>
    /// Does the work of one call. The equal changes that are not over yet, <paramref name="before"/>, are over first, and
    /// when the caller of one had gone without an answer this call is its repeat, and gets its result.
    /// </summary>
    private async Task<CallToolResult> WorkAsync(
        ServedCall served, Call[] before, Func<CancellationToken, ValueTask<CallToolResult>> work, CancellationToken stop)
    {
        if (before.Length > 0)
        {
            await Task.WhenAll(before.SelectMany(one => new[] { one.Work, one.FirstRequestIsOver.Task }))
                .WaitAsync(stop).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
            stop.ThrowIfCancellationRequested();
            Call? left;
            lock (_lock)
            {
                // Also one whose result another repeat has fetched by now. Only the first that waited here gets it.
                left = Array.Find(before, one => one.CallerLeft && !one.OnlyShows && !one.WentToOneThatWaited && !WasStopped(one));
                if (left != null)
                {
                    left.WentToOneThatWaited = true;
                    GiveToNoRepeat(left);
                }
            }

            if (left != null)
            {
                left.Served.Answered();
                return OutlookTools.OfAnEarlierCall(await left.Work.ConfigureAwait(false), left.EndedAt, left.IsRead);
            }
        }

        ServedCall.Current = served;
        return await work(stop).ConfigureAwait(false);
    }

    /// <summary>A caller went away without its answer. Called under the lock.</summary>
    private void LeftAlone(Call call)
    {
        if (call.Waiting > 0 || call.Values.Count > 0)
        {
            return;
        }

        if (call.IsRead)
        {
            _calls.Remove(call);
        }
        else
        {
            call.CallerLeft = true;
            Keep(call);
        }

        // Off this thread and out of the lock: what listens to a token runs inside Cancel.
        _ = call.Stop.CancelAsync();
    }

    /// <summary>Holds the result of a call for whoever asks for it, from now to its hour. Called under the lock.</summary>
    private void Keep(Call call)
    {
        if (!call.IsKept)
        {
            call.IsKept = true;
            _ = LetGoInTimeAsync(call);
        }
    }

    private async Task LetGoInTimeAsync(Call call)
    {
        await ((Task)call.Work).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
        lock (_lock)
        {
            // Kept under its values alone, and for no repeat: one that was stopped, of which whoever has a value is told so, and one
            // that only shows something.
            if (WasStopped(call) || call.OnlyShows)
            {
                _calls.Remove(call);
            }

            if (!_calls.Contains(call) && call.Values.Count == 0)
            {
                return;
            }

            // A timer and not the next call, so that a chat gone quiet holds no mail text either. LetGo ends it,
            // since it would hold the result for its hour.
            call.Hour = _time.CreateTimer(
                _ =>
                {
                    lock (_lock)
                    {
                        LetGo(call);
                    }
                },
                null,
                _keptFor,
                Timeout.InfiniteTimeSpan);
        }
    }

    /// <summary>
    /// The same call sent again gets this one's result no more. Who was given a value still fetches it. Called under the lock.
    /// </summary>
    private void GiveToNoRepeat(Call call)
    {
        _calls.Remove(call);
        if (call.Values.Count == 0)
        {
            call.Hour?.Dispose();
        }
    }

    /// <summary>Holds nothing of a call any more. Called under the lock.</summary>
    private void LetGo(Call call)
    {
        foreach (string value in call.Values)
        {
            _byValue.Remove(value);
        }

        call.Values.Clear();
        GiveToNoRepeat(call);
    }

    /// <summary>Whether the call ended because its caller had gone, and so without a result.</summary>
    private static bool WasStopped(Call call)
    {
        return call.Work.IsCanceled && call.Stop.IsCancellationRequested;
    }

    private static TimeSpan ConfiguredAnswerWithin()
    {
        string? raw = Environment.GetEnvironmentVariable(AnswerWithinVariable);
        return TimeSpan.FromMilliseconds(
            int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int value) && value > 0
                ? value
                : ComOperationBudgets.AnswerWithinMs);
    }

    /// <summary>One call at work or kept. Everything that changes in it changes under the lock.</summary>
    private sealed class Call(string tool, string key, long startedAt, ServedCall served)
    {
        internal string Tool { get; } = tool;

        internal bool IsRead { get; } = Reads.Contains(tool);

        internal bool OnlyShows { get; } = Shows.Contains(tool);

        internal string Key { get; } = key;

        internal long StartedAt { get; } = startedAt;

        internal ServedCall Served { get; } = served;

        internal Task<CallToolResult> Work { get; set; } = null!;

        /// <summary>When its result was made. Written by the work itself, so it stands once that is completed.</summary>
        internal DateTimeOffset EndedAt { get; set; }

        /// <summary>Whether a caller was answered still_running.</summary>
        internal bool SaidStillRunning { get; set; }

        /// <summary>
        /// Whether another call came in after this one, also before its still_running answer: a repeat would otherwise get what
        /// was read before that call changed it. A look at a result with <c>wait_for_result</c> is none.
        /// </summary>
        internal bool CallerWentOn { get; set; }

        /// <summary>Whether everybody who waited for a change went away without an answer.</summary>
        internal bool CallerLeft { get; set; }

        /// <summary>Done once the request that made the call has its result, a value to ask by, or is known to have gone.</summary>
        internal TaskCompletionSource FirstRequestIsOver { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        /// <summary>Whether its work has ended and it is known whether its caller left.</summary>
        internal bool IsOver => Work.IsCompleted && FirstRequestIsOver.Task.IsCompleted;

        /// <summary>Whether an equal change that waited for this one got its result.</summary>
        internal bool WentToOneThatWaited { get; set; }

        /// <summary>Whether the same call sent again gets this one's result.</summary>
        internal bool TakesRepeats => Work.IsCompleted
            ? !OnlyShows && (CallerLeft || (SaidStillRunning && !CallerWentOn))
            : CallerLeft || SaidStillRunning;

        /// <summary>Tells the work that nobody wants it any more. Never disposed: it has no timer and no handle of its own.</summary>
        internal CancellationTokenSource Stop { get; } = new();

        /// <summary>How many requests wait for it at this moment.</summary>
        internal int Waiting { get; set; }

        /// <summary>What <c>wait_for_result</c> takes: one for each caller that was answered still_running and has not fetched the result.</summary>
        internal HashSet<string> Values { get; } = new(StringComparer.Ordinal);

        /// <summary>Whether its result outlives the requests that wait for it.</summary>
        internal bool IsKept { get; set; }

        /// <summary>Lets a kept result go when its time is up.</summary>
        internal ITimer? Hour { get; set; }
    }
}
