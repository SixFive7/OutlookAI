// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;
using System.Text;
using System.Text.Json;
using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// Hand-rolled stdio MCP client for the T3 tier (v3.MD section 0.6): spawns the built
/// server exe and speaks raw newline-delimited JSON-RPC - initialize,
/// notifications/initialized, tools/list, tools/call - proving the wire protocol
/// independent of the ModelContextProtocol package. Also the documented fallback
/// skeleton should the SDK ever be replaced (D31).
/// </summary>
public sealed class McpStdioClient : IAsyncDisposable
{
    /// <summary>
    /// The token a test passes to <see cref="StartAndInitializeAsync"/> before this client
    /// will send a <c>tools/call</c> for a tool that reaches the machine's own Outlook.
    /// <para>
    /// It exists because "CI-safe" was a claim in a class name rather than a fact: sixteen
    /// T3 files ran under <c>Category!=Live</c> and eleven of their tests attached to
    /// whatever Outlook was on the machine, which on the maintainer's box is a production
    /// mailbox. A comment cannot stop the twelfth from being written; a refusal can.
    /// </para>
    /// <para>
    /// A deliberate literal rather than a bool because it has to be VISIBLE to the pin that
    /// enforces the classification: <c>T1.LiveTierInventoryTests</c> reads the IL of every
    /// T3 class looking for exactly this string, and a unique string cannot be confused with
    /// a tool name that some other test merely asserts the schema of. A bool argument
    /// compiles to <c>ldc.i4.1</c>, which is indistinguishable from every other true.
    /// </para>
    /// </summary>
    public const string OutlookReachingToolsAllowed = "outlook-reaching-tools-allowed";

    /// <summary>
    /// The tools that reach Outlook - and the Windows Search index - for EVERY argument
    /// shape, so no test can call one and stay off the mailbox by validating badly.
    /// <para>
    /// The rest of the surface is judged by its arguments instead, and is therefore NOT
    /// listed here: <c>search</c>, <c>read</c>, <c>thread</c>, the draft tools,
    /// <c>move_mail</c> and the show-me tools all have a refusal that fires before any COM
    /// work, which is what the CI-safe half of this tier is built on. This guard reads the
    /// tool NAME only; it cannot tell a <c>search</c> that reaches
    /// Outlook from one that is refused, so that judgement stays with the
    /// class-level classification and with review.
    /// </para>
    /// </summary>
    /// <remarks>
    /// <c>internal</c> so <c>T1.LiveTierInventoryTests</c> can read the same roster this guard
    /// enforces at run time, and check the compiled IL of every live T3 class for a class that
    /// names one of these without handing this client the token - which throws on the first
    /// <c>tools/call</c>, in a tier no CI run ever executes.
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
    /// What this client may send (Q74 layer 3), decided once per process by
    /// <see cref="LiveWriteAccess.CurrentStdioPosture"/> - never by the test that started it. On
    /// the read-only machine every <c>tools/call</c> for a tool not classified read-only in
    /// <see cref="McpToolWriteClassification"/> is refused before a byte reaches the server: the
    /// server process writes through its OWN Outlook session, where the in-process
    /// <see cref="StoreWriteAllowlist"/> cannot see it.
    /// </summary>
    private readonly StdioWritePosture _writePosture;

    /// <summary>
    /// The Exchange VM's test-account gate (<see cref="StdioWritePosture.WritableHubOnly"/>): who a write may
    /// address and which items it may touch. Null under every other posture.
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
    /// A client whose server was never started, for T1 to drive the two gates in front of the
    /// wire under a posture of its choosing. It cannot reach anything: a call that passes both
    /// gates fails at the transport, because there is no process behind it.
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

    /// <summary>The posture this client was started under. For T1 and for a run's own output.</summary>
    internal StdioWritePosture WritePosture => _writePosture;

    /// <summary>Path of the built server exe (baked into the test assembly at build time).</summary>
    public static string ServerExePath =>
        typeof(McpStdioClient).Assembly
            .GetCustomAttributes<AssemblyMetadataAttribute>()
            .FirstOrDefault(a => a.Key == "McpServerExePath")?.Value
        ?? throw new InvalidOperationException("AssemblyMetadata 'McpServerExePath' is missing.");

    /// <summary>Spawns the server and completes the initialize handshake.</summary>
    /// <param name="timeout">Overall client timeout.</param>
    /// <param name="environment">
    /// Extra environment variables for the server process. Used by the supervision tests
    /// to inject a COM-host fault and shorten the deadline: the timeout/kill/respawn path
    /// is only observable by actually exceeding a budget, and waiting out the real
    /// two-minute one in every such test would make the suite unusable.
    /// </param>
    /// <param name="outlookReachingTools">
    /// Pass <see cref="OutlookReachingToolsAllowed"/> to permit the tools listed in
    /// <c>ToolsThatAlwaysReachOutlook</c>. Anything else - null included - makes this client
    /// refuse them, so a test that has not thought about mailbox contact cannot make it by
    /// accident.
    /// </param>
    /// <param name="workingDirectory">
    /// The server's working directory: the exe's own folder unless a test says otherwise. Claude
    /// Code starts the server in the session's project folder, which is what
    /// <c>ServerWorkingDirectoryCiTests</c> does.
    /// </param>
    /// <param name="exePath">
    /// Another server than the one built with these tests: a released one the live runner staged, which
    /// <c>LiveWindowPlaceMeasurementTests</c> compares this commit's with.
    /// </param>
    /// <summary>
    /// The MCP revision this client speaks, and the one every T3 assertion is written
    /// against. Sent in <c>initialize</c> and compared against what the server answers.
    /// </summary>
    public const string ProtocolVersion = "2025-06-18";

    public static async Task<McpStdioClient> StartAndInitializeAsync(
        TimeSpan? timeout = null,
        IReadOnlyDictionary<string, string>? environment = null,
        string? outlookReachingTools = null,
        string? workingDirectory = null,
        string? exePath = null)
    {
        exePath ??= ServerExePath;
        if (!File.Exists(exePath))
        {
            throw new InvalidOperationException($"Server exe not found at '{exePath}' - build OutlookAI.McpServer first.");
        }

        // Before the process exists, so a posture that cannot be decided never leaves a server
        // running behind it. Never throws: undecidable is ReadOnly (LiveWriteAccess.StdioPostureFor).
        StdioWritePosture writePosture = LiveWriteAccess.CurrentStdioPosture;

        var cts = new CancellationTokenSource(timeout ?? TimeSpan.FromSeconds(180));
        var utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        var psi = new ProcessStartInfo(exePath)
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = workingDirectory ?? Path.GetDirectoryName(exePath)!,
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
        Task<string> stderrTask = server.StandardError.ReadToEndAsync(cts.Token);
        // The hub-only posture is only ever decided where the item check is armed; if it somehow is not,
        // the client has no gate and refuses every write (RefuseBeforeSending).
        StdioHubOnlyGate? hubGate = writePosture == StdioWritePosture.WritableHubOnly && LiveRunItemCheck.Current is { } check
            ? new StdioHubOnlyGate(check)
            : null;
        var client = new McpStdioClient(
            server,
            cts,
            stderrTask,
            string.Equals(outlookReachingTools, OutlookReachingToolsAllowed, StringComparison.Ordinal),
            writePosture,
            hubGate);

        JsonElement init = await client.RoundTripAsync("initialize", new
        {
            protocolVersion = ProtocolVersion,
            capabilities = new { },
            clientInfo = new { name = "OutlookAI.T3Client", version = "0.0.2" },
        });

        // COMPARED, not merely fetched. This used to be `_ = init...GetProperty(...)`, which
        // asserted the field EXISTS and nothing more: a server that negotiated a different
        // protocol version passed every T3 test silently, while a real client would have
        // disconnected. The whole T3 tier is a conformance suite, so the one field that says
        // which conformance is being claimed has to be checked.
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
        client._initializeResult = init.GetProperty("result").Clone();
        await client.NotifyAsync("notifications/initialized");
        return client;
    }

    /// <summary>
    /// The <c>result</c> object of the initialize handshake, kept because the handshake
    /// happens once and cannot be replayed on a live session - <c>instructions</c> and the
    /// advertised capabilities are only ever on the wire here.
    /// </summary>
    public JsonElement InitializeResult => _initializeResult;

    /// <summary>
    /// Whether a call that answers still_running is waited for with wait_for_result, as the answer tells an
    /// agent to (<c>RunningCalls</c>), so that every test gets the tool's own result however long it takes. Off
    /// for the tests that are about that answer.
    /// </summary>
    public bool WaitsForSlowCalls { get; set; } = true;

    /// <summary>The raw initialize result is re-fetchable via tools/list etc.; expose the process for asserts.</summary>
    public Process ServerProcess => _server;

    /// <summary>Sends a JSON-RPC notification (no response expected).</summary>
    public async Task NotifyAsync(string method)
    {
        // Through the same gates as a request: a "notification" named tools/call carries no tool
        // name, which the read-only posture refuses as unclassified rather than letting through.
        RefuseBeforeSending(method, null);
        await SendAsync(new { jsonrpc = "2.0", method });
    }

    /// <summary>Sends a JSON-RPC notification that carries parameters - <c>notifications/cancelled</c>, say.</summary>
    public async Task NotifyAsync(string method, object parameters)
    {
        RefuseBeforeSending(method, parameters);
        await SendAsync(new { jsonrpc = "2.0", method, @params = parameters });
    }

    /// <summary>
    /// Sends a request WITHOUT waiting for its answer, through the same gates as <see cref="RoundTripAsync"/>,
    /// and returns its id - for a test that cancels a request in flight. A later round trip skips whatever
    /// answer this one gets.
    /// </summary>
    public async Task<int> SendRequestAsync(string method, object parameters)
    {
        RefuseBeforeSending(method, parameters);
        int id = Interlocked.Increment(ref _nextId);
        await SendAsync(new { jsonrpc = "2.0", id, method, @params = parameters });
        return id;
    }

    /// <summary>Sends a request and returns the matching response envelope (throws on JSON-RPC error).</summary>
    public async Task<JsonElement> RoundTripAsync(string method, object parameters)
    {
        // Guarded HERE rather than in CallToolAsync because this is the only choke point:
        // the supervision and availability tests build their own tools/call envelopes and
        // send them straight through, so a check on the convenience helpers would leave the
        // two files that reach Outlook hardest unguarded.
        RefuseBeforeSending(method, parameters);

        int id = Interlocked.Increment(ref _nextId);
        await SendAsync(new { jsonrpc = "2.0", id, method, @params = parameters });
        JsonElement root = await McpWire.ReadResponseAsync(_server.StandardOutput, id, method, _cts.Token, DrainStderrAsync);
        if (WaitsForSlowCalls && string.Equals(method, "tools/call", StringComparison.Ordinal) && StillRunningCall(root) is string slow)
        {
            return await RoundTripAsync(method, new { name = "wait_for_result", arguments = new { call = slow } });
        }

        // What a result named, for the hub-only gate to judge a later write by.
        if (_hubGate != null && string.Equals(method, "tools/call", StringComparison.Ordinal))
        {
            ObserveForHubGate(root);
        }

        return root;
    }

    /// <summary>The value in a still_running answer, or null for any other.</summary>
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

    /// <summary>Lists tool names via tools/list.</summary>
    public async Task<IReadOnlyList<string>> ListToolNamesAsync()
    {
        JsonElement list = await RoundTripAsync("tools/list", new { });
        return list.GetProperty("result").GetProperty("tools").EnumerateArray()
            .Select(t => t.GetProperty("name").GetString()!)
            .ToList();
    }

    /// <summary>
    /// Calls a tool and returns the first text content parsed as JSON (all OutlookAI
    /// tools return a single JSON text block). Asserts isError is not set.
    /// </summary>
    /// <remarks>
    /// A tool error is NOT a transport failure and is not thrown here. Domain failures now
    /// set MCP <c>isError</c> - they used to be protocol-level successes whose text merely
    /// contained an error object - and the error payload is precisely what most of these
    /// tests assert on. Use <see cref="CallToolWithIsErrorAsync"/> when the flag itself
    /// matters; a genuine protocol fault still throws from <see cref="RoundTripAsync"/>.
    /// </remarks>
    public async Task<JsonElement> CallToolAsync(string name, object arguments)
    {
        (JsonElement payload, _) = await CallToolWithIsErrorAsync(name, arguments);
        return payload;
    }

    /// <summary>Calls a tool and returns both its payload and whether MCP flagged it as an error.</summary>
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
    /// Spends this server process's one writing-rules rejection, so a test whose subject is
    /// something else can assert on its own subject.
    /// <para>
    /// The server refuses the FIRST drafting call of every process on purpose and answers with
    /// the user's writing rules attached (<c>WritingRulesGate</c>); the retry is what gets
    /// through. Each of these tests spawns a fresh server, so each would otherwise meet that
    /// rejection instead of the validation error, refusal or draft it came to check.
    /// </para>
    /// <para>
    /// The priming call supplies BOTH body and body_html, which the tool layer rejects as
    /// mutually exclusive before any COM work. So it costs one round trip and can never reach
    /// Outlook - not even if the gate does not fire, which is a legitimate state (a user who
    /// cleared their rules has none to deliver). Nothing is asserted here for that reason.
    /// </para>
    /// </summary>
    public async Task PrimeWritingRulesGateAsync()
    {
        // On the Exchange VM's test account the hub-only gate judges even this call, which the server
        // rejects before any Outlook work: there it names the hub and carries the tag and the run's marker
        // (2026-10-08), so the gate lets it through to be rejected.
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

    /// <summary>Calls a tool whose result is plain text (echo), returning the raw text.</summary>
    public async Task<string> CallToolRawTextAsync(string name, object arguments)
    {
        JsonElement call = await RoundTripAsync("tools/call", new { name, arguments });
        return call.GetProperty("result").GetProperty("content").EnumerateArray()
            .First(c => c.GetProperty("type").GetString() == "text")
            .GetProperty("text").GetString()!;
    }

    /// <summary>Closes stdin and waits for the server to exit (leak guard, Phase-0 fact).</summary>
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

    /// <summary>Kills the server (if still alive) and returns captured stderr.</summary>
    public Task<string> DrainStderrAsync() => McpWire.DrainStderrAsync(_server, _stderrTask);

    /// <summary>
    /// Both gates in front of the wire, in order, for one outgoing message. Only a
    /// <c>tools/call</c> is judged; everything else - initialize, tools/list, notifications -
    /// reaches no tool.
    /// </summary>
    private void RefuseBeforeSending(string method, object? parameters)
    {
        if (!string.Equals(method, "tools/call", StringComparison.Ordinal))
        {
            return;
        }

        string? tool = ToolNameOf(parameters);

        // First the machine's write posture (Q74 layer 3): on the read-only machine nothing that
        // is not classified read-only leaves this process, whatever the test declared.
        string? writeRefusal = McpToolWriteClassification.RefusalFor(_writePosture, tool);
        if (writeRefusal != null)
        {
            throw new InvalidOperationException(writeRefusal);
        }

        // On the Exchange VM's test account: whom the write addresses and which items it touches.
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

        // Then the test's own declaration of mailbox contact.
        RefuseUndeclaredOutlookContact(tool);

        // And Q93's: audit_log reads the server machine's real audit log, so a client that has
        // not declared contact with the machine's data may not call it (Q86/Q93).
        if (parameters is not null)
        {
            RefuseUndeclaredAuditLogContact(parameters);
        }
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

    /// <summary>Hands the JSON text of a tool result to the hub-only gate. Never throws.</summary>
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
    /// The tool a <c>tools/call</c>'s parameters name, or null.
    /// </summary>
    /// <remarks>
    /// The parameters are serialised to read the tool name because the callers pass
    /// anonymous types, and reflecting over those would break the moment one of them named
    /// the property differently. Serialising is what goes on the wire anyway, so this reads
    /// exactly what the server would have been asked for.
    /// </remarks>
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

    /// <summary>
    /// Fails the test rather than the mailbox: a <c>tools/call</c> naming a tool that always
    /// reaches Outlook is refused unless the test declared it.
    /// </summary>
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
            + "T1 LiveTierInventoryTests pins that pairing.");
    }

    /// <summary>
    /// Fails the test rather than the machine's audit log: a <c>tools/call</c> the server would
    /// answer by WRITING its audit log, without Outlook being involved at all - or by READING it,
    /// which is all <c>audit_log</c> does (Q93) - is refused unless the test declared contact with
    /// the machine's own data (Q86).
    /// <para>
    /// The server this client starts is the shipped executable, and nothing may redirect a
    /// shipped process's audit log - no setting, no environment variable - so whatever it audits
    /// lands in the real <c>%LOCALAPPDATA%\OutlookAI\audit.log</c>, the maintainer's own, which
    /// his OutlookAI is appending to at the same time. The test process's own redirect
    /// (<c>AuditIsolation</c>) cannot reach it. Almost every audited path needs Outlook first and a
    /// real item, which this tier never has. One does not: <c>discard_draft</c> refuses an EntryID
    /// the server did not create BEFORE any COM work, and audits the refusal. That pin moved to
    /// <c>T1/DraftValidationTests</c>, in-process, where the redirect applies.
    /// </para>
    /// <para>
    /// Narrow on purpose, like the Outlook guard: a hit id is still sent, because in a fresh server
    /// it fails id resolution before the registry check and writes nothing.
    /// </para>
    /// </summary>
    private void RefuseUndeclaredAuditLogContact(object parameters)
    {
        if (_outlookReachingToolsAllowed)
        {
            return;
        }

        JsonElement envelope = JsonSerializer.SerializeToElement(parameters);
        if (envelope.ValueKind != JsonValueKind.Object
            || !envelope.TryGetProperty("name", out JsonElement nameProperty))
        {
            return;
        }

        string? tool = nameProperty.GetString();
        JsonElement arguments = envelope.TryGetProperty("arguments", out JsonElement args) ? args : default;
        string? refusal = DescribeAuditLogContact(tool, arguments);
        if (refusal == null)
        {
            return;
        }

        throw new InvalidOperationException(
            refusal + " The server process this tier starts appends to the machine's REAL audit log, which no test "
            + "may write or read: move the assertion in-process (T1, where AuditIsolation redirects the log), or "
            + "into a class carrying Category=Live that starts this client with outlookReachingTools: "
            + $"{nameof(McpStdioClient)}.{nameof(OutlookReachingToolsAllowed)}.");
    }

    /// <summary>
    /// Why this call would make the server touch its audit log, or null when it would not. Pure, and
    /// internal, so the predicate is pinned on its own as well as through a refused call.
    /// </summary>
    internal static string? DescribeAuditLogContact(string? tool, JsonElement arguments)
    {
        if (string.Equals(tool, "audit_log", StringComparison.Ordinal))
        {
            // Q93. The server reads the log its own process appends to, which for this tier is the
            // machine's REAL one, for every argument shape that passes validation - and a failing
            // assertion would print what it read. Its validation and its reading are pinned in T1,
            // in-process, where the log is the test run's throwaway one.
            return "'audit_log' READS the server's audit log - on this machine the maintainer's real one - for every "
                + "argument shape that passes validation.";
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
                    + "refusal is AUDITED before any COM work.";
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
            // Teardown must not mask test failures.
        }
        finally
        {
            _hubGate?.Dispose();
            _server.Dispose();
            _cts.Dispose();
        }
    }
}
