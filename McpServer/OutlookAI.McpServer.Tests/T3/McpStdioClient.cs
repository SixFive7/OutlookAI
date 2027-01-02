// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;
using System.Text;
using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// An MCP client for the tests over the wire: it starts the built server and speaks JSON-RPC over its stdio, one message a line,
/// without the SDK, so that the protocol itself is proven. In front of the wire it refuses what a test may not send.
/// </summary>
public sealed class McpStdioClient : IAsyncDisposable
{
    /// <summary>
    /// What a test passes to <see cref="StartAndInitializeAsync"/> to say that it means to reach the machine's own Outlook.
    /// Without it this client refuses the tools that do, because a test that did so by accident would read, on a PC with a real
    /// mailbox, that mailbox.
    /// <para>
    /// A text and not a bool, so that <c>T1/LiveTierInventoryTests</c> finds it in a test's compiled code: a true there looks
    /// like every other.
    /// </para>
    /// </summary>
    public const string OutlookReachingToolsAllowed = "outlook-reaching-tools-allowed";

    /// <summary>
    /// The tools that reach Outlook and the Windows Search index with any arguments. The others have arguments that are refused
    /// before Outlook is asked, and the tests without Outlook are built on those refusals. This list goes by the tool's name
    /// alone, so whether the arguments of a <c>search</c> are refused is for whoever writes the test to see.
    /// </summary>
    /// <remarks>
    /// <c>T1/LiveTierInventoryTests</c> reads it too: a live test that names one of these and does not declare it would only fail
    /// on a test machine.
    /// </remarks>
    internal static readonly string[] ToolsThatAlwaysReachOutlook =
    {
        "outlook_health",
        "list_accounts",
        "list_folders",
        "find_folder",
    };

    private readonly Process _server;
    private readonly CancellationTokenSource _cts;
    private readonly Task<string> _stderrTask;
    private readonly bool _outlookReachingToolsAllowed;

    /// <summary>
    /// What this client may send, by the machine's profile and never by the test (<see cref="LiveWriteAccess.CurrentStdioPosture"/>).
    /// On a read-only machine it refuses every tool that <see cref="McpToolWriteClassification"/> does not call read-only. The
    /// server writes through an Outlook session of its own, which <see cref="StoreWriteAllowlist"/> in the test's process does
    /// not see.
    /// </summary>
    private readonly StdioWritePosture _writePosture;

    /// <summary>
    /// On the Exchange VM's test account (<see cref="StdioWritePosture.WritableHubOnly"/>): to whom a write may go and which
    /// items it may touch. Null everywhere else.
    /// </summary>
    private readonly StdioHubOnlyGate? _hubGate;
    private int _nextId;
    private JsonElement _initializeResult;

    private McpStdioClient(
        Process server,
        CancellationTokenSource cts,
        Task<string> stderrTask,
        bool outlookReachingToolsAllowed,
        StdioWritePosture writePosture,
        StdioHubOnlyGate? hubGate)
    {
        _server = server;
        _cts = cts;
        _stderrTask = stderrTask;
        _outlookReachingToolsAllowed = outlookReachingToolsAllowed;
        _writePosture = writePosture;
        _hubGate = hubGate;
    }

    /// <summary>
    /// A client without a server, for T1 to try what it refuses under each posture. What it does not refuse fails, because there
    /// is nothing to send it to.
    /// </summary>
    internal static McpStdioClient Unstarted(StdioWritePosture writePosture, bool outlookReachingToolsAllowed, StdioHubOnlyGate? hubGate = null)
    {
        return new McpStdioClient(
            new Process(),
            new CancellationTokenSource(TimeSpan.FromSeconds(10)),
            Task.FromResult(string.Empty),
            outlookReachingToolsAllowed,
            writePosture,
            hubGate);
    }

    /// <summary>The built server; the build writes its path into the test assembly.</summary>
    public static string ServerExePath =>
        typeof(McpStdioClient).Assembly
            .GetCustomAttributes<AssemblyMetadataAttribute>()
            .FirstOrDefault(a => a.Key == "McpServerExePath")?.Value
        ?? throw new InvalidOperationException("AssemblyMetadata 'McpServerExePath' is missing.");

    /// <summary>
    /// The MCP version this client speaks and every T3 test is written against. It is sent in <c>initialize</c> and compared with
    /// what the server answers.
    /// </summary>
    public const string ProtocolVersion = "2025-06-18";

    /// <summary>Starts the server and does the initialize handshake.</summary>
    /// <param name="timeout">How long this client lives.</param>
    /// <param name="environment">
    /// More environment variables for the server. With them a test makes the COM host fail and shortens its deadline, which is
    /// two minutes otherwise.
    /// </param>
    /// <param name="outlookReachingTools">
    /// <see cref="OutlookReachingToolsAllowed"/>, to allow the tools in <c>ToolsThatAlwaysReachOutlook</c>. With anything else
    /// this client refuses them.
    /// </param>
    /// <param name="workingDirectory">
    /// The server's working directory, its own folder when not given. Claude Code starts it in the chat's project folder, which
    /// <c>ServerWorkingDirectoryTests</c> does too.
    /// </param>
    public static async Task<McpStdioClient> StartAndInitializeAsync(
        TimeSpan? timeout = null,
        IReadOnlyDictionary<string, string>? environment = null,
        string? outlookReachingTools = null,
        string? workingDirectory = null)
    {
        if (!File.Exists(ServerExePath))
        {
            throw new InvalidOperationException($"Server exe not found at '{ServerExePath}' - build OutlookAI.McpServer first.");
        }

        // Before the server starts, so that a failure here leaves none running. What cannot be decided is read-only.
        StdioWritePosture writePosture = LiveWriteAccess.CurrentStdioPosture;

        // That posture comes with this check. Should it be missing, the client has no gate and refuses every write.
        StdioHubOnlyGate? hubGate = writePosture == StdioWritePosture.WritableHubOnly && LiveRunItemCheck.Current is { } check
            ? new StdioHubOnlyGate(check)
            : null;

        var cts = new CancellationTokenSource(timeout ?? TimeSpan.FromSeconds(180));
        var utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        var psi = new ProcessStartInfo(ServerExePath)
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = workingDirectory ?? Path.GetDirectoryName(ServerExePath)!,
            StandardInputEncoding = utf8NoBom,
            StandardOutputEncoding = utf8NoBom,
            StandardErrorEncoding = utf8NoBom,
        };

        if (environment != null)
        {
            foreach (KeyValuePair<string, string> entry in environment)
            {
                psi.Environment[entry.Key] = entry.Value;
            }
        }

        Process server = Process.Start(psi)
            ?? throw new InvalidOperationException("Failed to start the server process.");
        var client = new McpStdioClient(
            server,
            cts,
            server.StandardError.ReadToEndAsync(cts.Token),
            string.Equals(outlookReachingTools, OutlookReachingToolsAllowed, StringComparison.Ordinal),
            writePosture,
            hubGate);

        try
        {
            await client.ShakeHandsAsync();
            return client;
        }
        catch
        {
            // Nobody else has this client yet, so nobody else would end its server.
            await client.DisposeAsync();
            throw;
        }
    }

    private async Task ShakeHandsAsync()
    {
        JsonElement init = await RoundTripAsync("initialize", new
        {
            protocolVersion = ProtocolVersion,
            capabilities = new { },
            clientInfo = new { name = "OutlookAI.T3Client", version = "0.0.2" },
        });

        // Compared, because a real client would leave a server of another version, while every test here would pass.
        string negotiated = init.GetProperty("result").GetProperty("protocolVersion").GetString()
            ?? throw new InvalidOperationException("The server's initialize result carried no protocolVersion string.");
        if (!string.Equals(negotiated, ProtocolVersion, StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                $"MCP protocol version mismatch: this client speaks '{ProtocolVersion}' and the server negotiated "
                + $"'{negotiated}'. Every T3 assertion below is written against '{ProtocolVersion}'. Either the SDK was "
                + "upgraded to a newer revision (update this client and re-read the T3 expectations against it), or the "
                + "server is answering with a version it does not implement.");
        }
        _initializeResult = init.GetProperty("result").Clone();
        await NotifyAsync("notifications/initialized");
    }

    /// <summary>
    /// The <c>result</c> of the initialize handshake, the one place on the wire for the instructions and the capabilities.
    /// </summary>
    public JsonElement InitializeResult => _initializeResult;

    /// <summary>
    /// Whether a call that answers still_running is waited for with wait_for_result, as the answer tells an AI to, so that a test
    /// gets the tool's own result however long it takes. Off for the tests about that answer.
    /// </summary>
    public bool WaitsForSlowCalls { get; set; } = true;

    /// <summary>The server's process.</summary>
    public Process ServerProcess => _server;

    /// <summary>Sends a notification, which gets no answer.</summary>
    public async Task NotifyAsync(string method)
    {
        // Refused like a request: a "notification" named tools/call names no tool, and a read-only machine refuses that.
        RefuseBeforeSending(method, null);
        await SendAsync(new { jsonrpc = "2.0", method });
    }

    /// <summary>Sends a notification with parameters, such as <c>notifications/cancelled</c>.</summary>
    public async Task NotifyAsync(string method, object parameters)
    {
        RefuseBeforeSending(method, parameters);
        await SendAsync(new { jsonrpc = "2.0", method, @params = parameters });
    }

    /// <summary>
    /// Sends a request and gives its id without waiting for the answer, for a test that cancels it. A later
    /// <see cref="RoundTripAsync"/> reads past that answer.
    /// </summary>
    public async Task<int> SendRequestAsync(string method, object parameters)
    {
        RefuseBeforeSending(method, parameters);
        int id = Interlocked.Increment(ref _nextId);
        await SendAsync(new { jsonrpc = "2.0", id, method, @params = parameters });
        return id;
    }

    /// <summary>Sends a request and gives its response. Throws on a JSON-RPC error.</summary>
    public async Task<JsonElement> RoundTripAsync(string method, object parameters)
    {
        // Here and not in CallToolAsync, because some tests make their own tools/call and send it through this method.
        RefuseBeforeSending(method, parameters);

        int id = Interlocked.Increment(ref _nextId);
        await SendAsync(new { jsonrpc = "2.0", id, method, @params = parameters });
        JsonElement root = await McpWire.ReadResponseAsync(_server.StandardOutput, id, method, _cts.Token, DrainStderrAsync);
        if (WaitsForSlowCalls && string.Equals(method, "tools/call", StringComparison.Ordinal) && StillRunningCall(root) is string slow)
        {
            return await RoundTripAsync(method, new { name = "wait_for_result", arguments = new { call = slow } });
        }

        // The gate judges a later write by what an answer named.
        if (_hubGate != null && string.Equals(method, "tools/call", StringComparison.Ordinal))
        {
            ObserveForHubGate(root);
        }

        return root;
    }

    /// <summary>The value to wait with in a still_running answer, or null for any other.</summary>
    internal static string? StillRunningCall(JsonElement response)
    {
        const string status = "{\"status\":\"still_running\"";
        if (!response.TryGetProperty("result", out JsonElement result)
            || !result.TryGetProperty("content", out JsonElement content)
            || content.ValueKind != JsonValueKind.Array
            || content.GetArrayLength() == 0
            || !content[0].TryGetProperty("text", out JsonElement text)
            || text.GetString()?.StartsWith(status, StringComparison.Ordinal) != true)
        {
            return null;
        }

        using JsonDocument answer = JsonDocument.Parse(text.GetString()!);
        return answer.RootElement.GetProperty("call").GetString();
    }

    /// <summary>The names of the tools.</summary>
    public async Task<IReadOnlyList<string>> ListToolNamesAsync()
    {
        JsonElement list = await RoundTripAsync("tools/list", new { });
        return list.GetProperty("result").GetProperty("tools").EnumerateArray()
            .Select(t => t.GetProperty("name").GetString()!)
            .ToList();
    }

    /// <summary>
    /// Calls a tool and gives its answer, which is one block of JSON. An error of the tool is an answer too and is not thrown:
    /// most tests here are about those. <see cref="CallToolWithIsErrorAsync"/> gives the flag with it.
    /// </summary>
    public async Task<JsonElement> CallToolAsync(string name, object arguments)
    {
        (JsonElement payload, _) = await CallToolWithIsErrorAsync(name, arguments);
        return payload;
    }

    /// <summary>Calls a tool and gives its answer and whether MCP marks it as an error.</summary>
    public async Task<(JsonElement Payload, bool IsError)> CallToolWithIsErrorAsync(string name, object arguments)
    {
        JsonElement call = await RoundTripAsync("tools/call", new { name, arguments });
        JsonElement result = call.GetProperty("result");
        bool isError = result.TryGetProperty("isError", out JsonElement flag) && flag.ValueKind == JsonValueKind.True;

        string? text = result.GetProperty("content").EnumerateArray()
            .First(c => c.GetProperty("type").GetString() == "text")
            .GetProperty("text").GetString();
        if (text == null)
        {
            throw new InvalidOperationException($"tools/call {name} returned no text content.");
        }

        using JsonDocument doc = JsonDocument.Parse(text);
        return (doc.RootElement.Clone(), isError);
    }

    /// <summary>
    /// Takes the one refusal that hands over the user's writing rules (<c>WritingRulesGate</c>), which the first drafting call of
    /// every server gets, so that the next call of the test meets what the test is about.
    /// <para>
    /// This call gives both body and body_html, which is refused before Outlook is asked. So it never makes a draft, also where
    /// the user has no writing rules and nothing is handed over. That is why nothing is asserted here.
    /// </para>
    /// </summary>
    public async Task PrimeWritingRulesGateAsync()
    {
        // On the Exchange VM's test account the gate judges this call too, so there it goes to the hub and has the tag and the
        // run's marker in its subject.
        string address = _hubGate?.Hub ?? "nobody@example.invalid";
        string subject = _hubGate == null
            ? "writing-rules gate priming"
            : LiveOutlookTestMailer.TaggedSubject(LiveRunMarker.Current, "writing-rules gate priming");
        await CallToolWithIsErrorAsync("new_draft", new
        {
            account = address,
            to = address,
            subject,
            body = "priming",
            body_html = "<p>priming</p>",
            display = false,
        });
    }

    /// <summary>Closes stdin and waits for the server to exit, as it has to when a chat ends.</summary>
    public async Task<bool> CloseAndAwaitExitAsync(TimeSpan timeout)
    {
        _server.StandardInput.Close();
        using var exitCts = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token);
        exitCts.CancelAfter(timeout);
        try
        {
            await _server.WaitForExitAsync(exitCts.Token);
            return true;
        }
        catch (OperationCanceledException)
        {
            return false;
        }
    }

    /// <summary>
    /// Closes the server as <see cref="CloseAndAwaitExitAsync"/> does and gives all it wrote to stderr, for a test about that.
    /// It throws when the server does not exit or its stderr cannot be read.
    /// </summary>
    public async Task<string> CloseAndReadStderrAsync()
    {
        if (!await CloseAndAwaitExitAsync(TimeSpan.FromSeconds(60)))
        {
            throw new InvalidOperationException("The server did not exit within 60 s after its stdin was closed.");
        }

        return await _stderrTask.WaitAsync(TimeSpan.FromSeconds(10));
    }

    /// <summary>Ends the server when it still runs, and gives what it wrote to stderr.</summary>
    private Task<string> DrainStderrAsync() => McpWire.DrainStderrAsync(_server, _stderrTask);

    /// <summary>
    /// Throws for a message this test may not send. Only a <c>tools/call</c> is judged: nothing else reaches a tool.
    /// </summary>
    private void RefuseBeforeSending(string method, object? parameters)
    {
        if (!string.Equals(method, "tools/call", StringComparison.Ordinal))
        {
            return;
        }

        string? tool = ToolNameOf(parameters);

        // First the machine: on a read-only one only a tool that reads leaves this process, whatever the test declared.
        string? writeRefusal = McpToolWriteClassification.RefusalFor(_writePosture, tool);
        if (writeRefusal != null)
        {
            throw new InvalidOperationException(writeRefusal);
        }

        // On the Exchange VM's test account: to whom the write goes and which items it touches.
        if (_writePosture == StdioWritePosture.WritableHubOnly)
        {
            string? hubRefusal = _hubGate == null
                ? StdioHubOnlyGate.Refused + ": this client has no hub-only gate, so on this machine it sends no tool that is not read-only."
                : _hubGate.RefusalFor(tool, ArgumentsOf(parameters));
            if (hubRefusal != null && (_hubGate != null || McpToolWriteClassification.Classify(tool) != McpToolEffect.ReadOnly))
            {
                throw new InvalidOperationException(hubRefusal);
            }
        }

        // Then whether the test declared that it reaches Outlook.
        RefuseUndeclaredOutlookContact(tool);

        // And the real audit log, which audit_log reads.
        RefuseUndeclaredAuditLogContact(tool, ArgumentsOf(parameters));
    }

    /// <summary>The <c>arguments</c> object of a <c>tools/call</c>'s parameters, or an undefined element.</summary>
    private static JsonElement ArgumentsOf(object? parameters)
    {
        if (parameters == null)
        {
            return default;
        }

        JsonElement envelope = JsonSerializer.SerializeToElement(parameters);
        return envelope.ValueKind == JsonValueKind.Object && envelope.TryGetProperty("arguments", out JsonElement arguments)
            ? arguments.Clone()
            : default;
    }

    /// <summary>Gives a tool's answer to the gate of the test account. Never throws.</summary>
    private void ObserveForHubGate(JsonElement response)
    {
        try
        {
            if (!response.TryGetProperty("result", out JsonElement result)
                || !result.TryGetProperty("content", out JsonElement content)
                || content.ValueKind != JsonValueKind.Array)
            {
                return;
            }

            foreach (JsonElement block in content.EnumerateArray())
            {
                if (block.TryGetProperty("type", out JsonElement type) && type.GetString() == "text"
                    && block.TryGetProperty("text", out JsonElement text) && text.ValueKind == JsonValueKind.String)
                {
                    using JsonDocument doc = JsonDocument.Parse(text.GetString()!);
                    _hubGate!.Observe(doc.RootElement);
                }
            }
        }
        catch (JsonException)
        {
            // A result that is not JSON names no hit.
        }
    }

    /// <summary>
    /// The tool that the parameters of a <c>tools/call</c> name, or null. Read from the JSON, because that is what the server
    /// gets; the callers pass anonymous types.
    /// </summary>
    private static string? ToolNameOf(object? parameters)
    {
        if (parameters == null)
        {
            return null;
        }

        JsonElement envelope = JsonSerializer.SerializeToElement(parameters);
        return envelope.ValueKind == JsonValueKind.Object
            && envelope.TryGetProperty("name", out JsonElement nameProperty)
            && nameProperty.ValueKind == JsonValueKind.String
                ? nameProperty.GetString()
                : null;
    }

    /// <summary>Refuses a tool that always reaches Outlook, unless the test declared it.</summary>
    private void RefuseUndeclaredOutlookContact(string? tool)
    {
        if (_outlookReachingToolsAllowed)
        {
            return;
        }

        if (tool == null || Array.IndexOf(ToolsThatAlwaysReachOutlook, tool) < 0)
        {
            return;
        }

        throw new InvalidOperationException(
            $"'{tool}' reaches the machine's own Outlook and the Windows Search index for every argument shape, "
            + "so it may not be called from a test that has not declared mailbox contact. Either call a tool whose "
            + "arguments are refused before any COM work, or move this test into a class carrying "
            + "Category=Live with Requires=OutlookInstance on the method, and start the client with "
            + $"outlookReachingTools: {nameof(McpStdioClient)}.{nameof(OutlookReachingToolsAllowed)}. "
            + "T1 LiveTierInventoryTests holds the two together.");
    }

    /// <summary>
    /// Refuses a call for which the server would write or read its audit log, unless the test declared that it reaches the
    /// machine's own data.
    /// <para>
    /// The server here is the shipped program, and nothing redirects the log of that one, so its lines are in the real
    /// <c>%LOCALAPPDATA%\OutlookAI\audit.log</c>. Nearly every audited step needs Outlook and a real item first. One does not:
    /// <c>discard_draft</c> refuses an EntryID that the server did not make before Outlook is asked, and writes a line about it.
    /// <c>T1/DraftValidationTests</c> holds that refusal, over a log of its own.
    /// </para>
    /// <para>
    /// A hit id goes through: a new server knows none, so the call ends before that line.
    /// </para>
    /// </summary>
    private void RefuseUndeclaredAuditLogContact(string? tool, JsonElement arguments)
    {
        if (_outlookReachingToolsAllowed)
        {
            return;
        }

        string? refusal = DescribeAuditLogContact(tool, arguments);
        if (refusal == null)
        {
            return;
        }

        throw new InvalidOperationException(
            refusal + " The server process these tests start writes to the machine's real audit log, which no test "
            + "may write or read: move the assertion in-process (T1, where AuditIsolation redirects the log), or "
            + "into a class carrying Category=Live that starts this client with outlookReachingTools: "
            + $"{nameof(McpStdioClient)}.{nameof(OutlookReachingToolsAllowed)}.");
    }

    /// <summary>Why this call would make the server write or read its audit log, or null when it would not.</summary>
    internal static string? DescribeAuditLogContact(string? tool, JsonElement arguments)
    {
        if (string.Equals(tool, "audit_log", StringComparison.Ordinal))
        {
            // It reads the real log, and a failed assertion would print what it read. T1 holds the tool, over a log of its own.
            return "'audit_log' reads the server's audit log, the real one of whoever runs the tests, for every "
                + "argument shape that passes validation.";
        }

        if (string.Equals(tool, "manage_signature", StringComparison.Ordinal)
            && arguments.ValueKind == JsonValueKind.Object
            && arguments.TryGetProperty("action", out JsonElement action)
            && string.Equals(action.ToString(), "delete", StringComparison.OrdinalIgnoreCase)
            && !arguments.TryGetProperty("default_for", out _))
        {
            // With default_for it is refused before anything is done.
            return "'manage_signature' with action delete deletes a signature of whoever runs the tests, when there is one "
                + "of that name, and writes that to the audit log.";
        }

        if (string.Equals(tool, "discard_draft", StringComparison.Ordinal))
        {
            string? id = arguments.ValueKind == JsonValueKind.Object
                && arguments.TryGetProperty("id", out JsonElement idProperty)
                && idProperty.ValueKind == JsonValueKind.String
                    ? idProperty.GetString()
                    : null;
            if (!string.IsNullOrWhiteSpace(id) && !IsHitId(id!))
            {
                return "'discard_draft' with an id that is not a hit id reaches the server's registry check, whose "
                    + "refusal goes to the audit log before Outlook is asked.";
            }
        }

        return null;
    }

    private static bool IsHitId(string id)
    {
        return id.Length > 1 && id[0] == 'h' && id.Skip(1).All(char.IsAsciiDigit);
    }

    private Task SendAsync(object message) => McpWire.SendAsync(_server.StandardInput, message, _cts.Token);

    public async ValueTask DisposeAsync()
    {
        try
        {
            if (!_server.HasExited)
            {
                _server.Kill(entireProcessTree: true);
                await _server.WaitForExitAsync(new CancellationTokenSource(TimeSpan.FromSeconds(10)).Token);
            }
        }
        catch (Exception)
        {
            // A failure here must not hide that of the test.
        }
        finally
        {
            _hubGate?.Dispose();
            _server.Dispose();
            _cts.Dispose();
        }
    }
}
