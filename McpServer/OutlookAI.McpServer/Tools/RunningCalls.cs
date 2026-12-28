using System.Collections.Frozen;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// Every tool answers within <see cref="ComOperationBudgets.AnswerWithinMs"/>, however long its work takes
/// (question 265 (a), decided by the maintainer 2026-12-28). A call that is not done by then answers
/// "still_running" with a value to ask by; its work goes on, and <c>wait_for_result</c> gives the tool's own result.
/// <para>
/// WHY. The apps give up on a slow call, each at its own limit - DeepSeek Harness after 60 s, Codex after
/// 300 s - and then the answer is lost while the work goes on. BrowserAI does the same with the same words and
/// numbers, so that an agent meets one way in both.
/// </para>
/// <para>
/// ONE PLACE, around every tool: a call-tool filter (<see cref="ServerHost"/>). It knows the tool's name and
/// its arguments, which the tools' own <c>GuardAsync</c> does not, and both are needed to see that a call is a
/// repeat. A new tool is covered without a line of its own.
/// </para>
/// <para>
/// THE SAME CALL AGAIN - same tool, same arguments. While the first one runs, the second joins it: one draft,
/// one move, one search. A CHANGE that finished after its caller had gone gives the repeat that result, once,
/// and does nothing a second time. That answer says so, because the user or another call may have changed what it
/// tells since: "Nothing was done just now" (<see cref="OutlookTools.OfAnEarlierCall"/>). A read that finished
/// runs again, since an old answer would hide newer mail; so does one that began before a change this server has
/// made since, whose answer would not show that change.
/// </para>
/// <para>
/// WHAT IS KEPT, in memory only, because a result holds mail text: the result of a call that answered
/// still_running, and of a change whose caller went away while Outlook was at work on it. It is let go when it is
/// handed over, and at the latest <see cref="KeptFor"/> after it was ready (question 269, the maintainer's words
/// of 2026-12-28: "the result stay in mem for max 1 hour. And can only be fetched once. Once fetched the mem is
/// released."). Handed over means given to a request that was still open. Every other result goes with its own answer.
/// </para>
/// <para>
/// THE VALUE an agent asks by is a secret, 128 random bits, "to prevent stealing data": whoever has it gets the
/// result. It stands in the answer to the caller and nowhere else - in no error, no log and no audit line. Every
/// caller that joined a call gets a value of its own and fetches the result once by it, since the first of two
/// agents would otherwise take it from the second; the result goes with the last value. Requests that wait on one value
/// at the same moment all get it.
/// </para>
/// <para>
/// WHEN THE CALLER GOES (an Esc, or the app's own limit), the work is told to stop once nobody waits for it
/// and nobody was given a value to ask by. It stops at its next step. What Outlook is already working on runs to its
/// end or its deadline, and other calls wait for that. A change waits for its answer, a read does not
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
    /// The longest the server stays at its end for a change that Outlook is at work on. A draft or a move takes 1 to 14 s,
    /// by the project's own measurements.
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
        "search", "thread", "read", "list_accounts", "list_folders", "find_folder", "list_signatures", "outlook_health", "audit_log");

    /// <summary>The one of this server process.</summary>
    internal static RunningCalls Shared { get; } = new(ConfiguredAnswerWithin(), KeptFor, TimeProvider.System);

    private readonly Lock _lock = new();
    private readonly Dictionary<string, Call> _byKey = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Call> _byValue = new(StringComparer.Ordinal);
    private readonly TimeSpan _answerWithin;
    private readonly TimeSpan _keptFor;
    private readonly TimeProvider _time;

    // How often a change has begun or ended: what a read that began at another count may not show.
    private int _changes;

    internal RunningCalls(TimeSpan answerWithin, TimeSpan keptFor, TimeProvider time)
    {
        _answerWithin = answerWithin;
        _keptFor = keptFor;
        _time = time;
    }

    /// <summary>How many calls are held at this moment, at work or finished. For the tests.</summary>
    internal (int ByKey, int ByValue) Held
    {
        get
        {
            lock (_lock)
            {
                return (_byKey.Count, _byValue.Count);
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
    /// still_running and a value to ask by when that takes longer than an answer may. <paramref name="work"/> is started
    /// only when no call with the same name and arguments has the answer already or is about to.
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
            Call call;
            bool isOver = false;
            lock (_lock)
            {
                if (!_byKey.TryGetValue(key, out call!) || (call.IsRead && call.Changes != Volatile.Read(ref _changes)))
                {
                    call = new Call(tool, key, _time.GetTimestamp(), served) { Changes = Volatile.Read(ref _changes) };
                    _byKey[key] = call;

                    // Off this thread, since the work may do something before its first wait - and not at all once
                    // its caller has gone, because the request it belongs to is then over.
                    CancellationToken stop = call.Stop.Token;
                    call.Work = Task.Run(
                        () =>
                        {
                            ServedCall.Current = call.Served;
                            return call.IsRead ? work(stop).AsTask() : ChangeAsync(call, work);
                        },
                        stop);
                }
                else
                {
                    isOver = !call.IsRead && call.Work.IsCompleted;
                }

                call.Waiting++;
            }

            CallToolResult? answer = await WaitForAsync(call, null, clock, cancellationToken).ConfigureAwait(false);
            if (answer != null)
            {
                await answered.CancelAsync().ConfigureAwait(false);
                return isOver ? OutlookTools.OfAnEarlierCall(answer, _time.GetElapsedTime(call.EndedAt)) : answer;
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
        Call? call;
        lock (_lock)
        {
            if (!_byValue.TryGetValue(value, out call))
            {
                return null;
            }

            call.Waiting++;
        }

        using var answered = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        CallToolResult? answer = await WaitForAsync(call, value, Task.Delay(_answerWithin, _time, answered.Token), cancellationToken).ConfigureAwait(false);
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
            changes = Task.WhenAll(_byKey.Values.Where(call => !call.IsRead).Select(call => call.Work));
            foreach (Call call in _byKey.Values)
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
            key.Append('\n').Append(name).Append('=').Append(JsonSerializer.Serialize(value));
        }

        return key.ToString();
    }

    /// <summary>
    /// Waits for <paramref name="call"/>, of which this is one <see cref="Call.Waiting"/>, by the
    /// <paramref name="value"/> its caller was given before, if any. Null: it was stopped before it was done, and has
    /// no result.
    /// </summary>
    private async Task<CallToolResult?> WaitForAsync(Call call, string? value, Task clock, CancellationToken cancellationToken)
    {
        await Task.WhenAny(call.Work, clock).ConfigureAwait(false);
        lock (_lock)
        {
            call.Waiting--;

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
                    value = RandomNumberGenerator.GetHexString(32, lowercase: true);
                    _byValue.Add(value, call);
                    call.Values.Add(value);
                    Keep(call);
                }

                return OutlookTools.StillRunning(value, call.Tool, (long)_time.GetElapsedTime(call.StartedAt).TotalSeconds);
            }

            // Handed over: from here this caller gets it no second time, and the same call does its work anew.
            Forget(call);
            if (value != null && call.Values.Remove(value))
            {
                _byValue.Remove(value);
            }

            if (call.Values.Count == 0)
            {
                call.Hour?.Dispose();
            }

            if (WasStopped(call))
            {
                return null;
            }

            call.Served.Answered();
        }

        return await call.Work.ConfigureAwait(false);
    }

    private async Task<CallToolResult> ChangeAsync(Call call, Func<CancellationToken, ValueTask<CallToolResult>> work)
    {
        Interlocked.Increment(ref _changes);
        try
        {
            return await work(call.Stop.Token).ConfigureAwait(false);
        }
        finally
        {
            call.EndedAt = _time.GetTimestamp();
            Interlocked.Increment(ref _changes);
        }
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
            Forget(call);
        }
        else
        {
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
            // A stopped one is kept under its values alone: whoever has one is told so.
            if (call.IsRead || WasStopped(call))
            {
                Forget(call);
            }

            if (!JoinsRepeats(call) && call.Values.Count == 0)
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

    /// <summary>Holds nothing of a call any more. Called under the lock.</summary>
    private void LetGo(Call call)
    {
        Forget(call);
        foreach (string value in call.Values)
        {
            _byValue.Remove(value);
        }

        call.Values.Clear();
        call.Hour?.Dispose();
    }

    /// <summary>The same call made again no longer joins this one. Called under the lock.</summary>
    private void Forget(Call call)
    {
        if (JoinsRepeats(call))
        {
            _byKey.Remove(call.Key);
        }
    }

    /// <summary>Whether the same call made again would join this one, and not a later one. Called under the lock.</summary>
    private bool JoinsRepeats(Call call)
    {
        return _byKey.TryGetValue(call.Key, out Call? held) && ReferenceEquals(held, call);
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

        internal string Key { get; } = key;

        internal long StartedAt { get; } = startedAt;

        internal ServedCall Served { get; } = served;

        /// <summary>When a change was over. Set before <see cref="Work"/> is.</summary>
        internal long EndedAt { get; set; }

        internal Task<CallToolResult> Work { get; set; } = null!;

        /// <summary>The count of <see cref="_changes"/> a read began at.</summary>
        internal int Changes { get; init; }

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
