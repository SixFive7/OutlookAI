// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The MCP protocol itself, from the handshake to the exit, without the SDK on the client's side. It needs neither Outlook nor
/// the index.
/// </summary>
public sealed class McpStdioConformanceTests
{
    [Fact]
    public async Task Handshake_ListsTools_And_CallsATool()
    {
        string exePath = McpStdioClient.ServerExePath;

        using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(120));
        var utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        var psi = new ProcessStartInfo(exePath)
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = Path.GetDirectoryName(exePath)!,
            StandardInputEncoding = utf8NoBom,
            StandardOutputEncoding = utf8NoBom,
            StandardErrorEncoding = utf8NoBom,
        };

        using Process server = Process.Start(psi)
            ?? throw new InvalidOperationException("Failed to start the server process.");
        Task<string> stderrTask = server.StandardError.ReadToEndAsync(cts.Token);

        try
        {
            // 1. initialize: the protocol's version and the server's name.
            JsonElement init = await RoundTripAsync(server, id: 1, method: "initialize", parameters: new
            {
                protocolVersion = "2025-06-18",
                capabilities = new { },
                clientInfo = new { name = "OutlookAI.T3Client", version = "0.0.1" },
            }, cts.Token);
            JsonElement initResult = init.GetProperty("result");
            Assert.False(string.IsNullOrWhiteSpace(initResult.GetProperty("protocolVersion").GetString()));
            Assert.False(string.IsNullOrWhiteSpace(initResult.GetProperty("serverInfo").GetProperty("name").GetString()));
            Assert.True(initResult.GetProperty("capabilities").TryGetProperty("tools", out _),
                "Server must advertise the tools capability.");
            // The instructions have to arrive as they are written: Claude Code puts them into every chat at its start, also
            // when it loads the tools later.
            Assert.Equal(ServerMetadata.Instructions, initResult.GetProperty("instructions").GetString());

            // 2. The notification that the client is ready, which gets no answer.
            await SendAsync(server, new { jsonrpc = "2.0", method = "notifications/initialized" }, cts.Token);

            // 3. tools/list. ToolListTests holds which tools there are.
            JsonElement list = await RoundTripAsync(server, id: 2, method: "tools/list", parameters: new { }, cts.Token);
            var names = list.GetProperty("result").GetProperty("tools").EnumerateArray()
                .Select(t => t.GetProperty("name").GetString())
                .ToList();
            Assert.Contains("list_signatures", names);

            // 4. tools/call, with list_signatures: what it answers is put together in OutlookAI.Core, so the call goes
            // through the whole server. It reads the folder of signatures and the registry, asks an Outlook that runs for
            // its profile, and starts none.
            JsonElement call = await RoundTripAsync(server, id: 3, method: "tools/call", parameters: new
            {
                name = "list_signatures",
                arguments = new { },
            }, cts.Token);
            JsonElement callResult = call.GetProperty("result");
            if (callResult.TryGetProperty("isError", out JsonElement isError))
            {
                Assert.False(isError.ValueKind == JsonValueKind.True, "list_signatures tool call reported isError=true.");
            }

            string? text = callResult.GetProperty("content").EnumerateArray()
                .First(c => c.GetProperty("type").GetString() == "text")
                .GetProperty("text").GetString();
            Assert.NotNull(text);
            using (JsonDocument signaturesDoc = JsonDocument.Parse(text!))
            {
                Assert.Equal(
                    JsonValueKind.Array,
                    signaturesDoc.RootElement.GetProperty("signatures").ValueKind);
            }

            // 5. The server ends when stdin closes, so that no chat leaves one behind.
            server.StandardInput.Close();
            using var exitCts = CancellationTokenSource.CreateLinkedTokenSource(cts.Token);
            exitCts.CancelAfter(TimeSpan.FromSeconds(30));
            try
            {
                await server.WaitForExitAsync(exitCts.Token);
            }
            catch (OperationCanceledException)
            {
                Assert.Fail("Server did not exit within 30 s after stdin was closed.");
            }

            // An app that watches the server takes any other code for a crash.
            Assert.True(server.ExitCode == 0, $"The server ended with {server.ExitCode}: {await DrainStderrAsync(server, stderrTask)}");
        }
        catch (Exception ex) when (ex is not Xunit.Sdk.XunitException)
        {
            string stderr = await DrainStderrAsync(server, stderrTask);
            throw new InvalidOperationException(
                $"T3 conformance run failed: {ex.Message}{Environment.NewLine}--- server stderr ---{Environment.NewLine}{stderr}", ex);
        }
        finally
        {
            if (!server.HasExited)
            {
                server.Kill(entireProcessTree: true);
            }
        }
    }

    /// <summary>A test that cannot start leaves no server for the tests after it.</summary>
    [Fact]
    public async Task AClientThatGetsNoAnswerToItsHandshake_EndsItsServer()
    {
        static IEnumerable<int> Servers()
        {
            return Process.GetProcessesByName(Path.GetFileNameWithoutExtension(McpStdioClient.ServerExePath)).Select(p =>
            {
                using (p)
                {
                    return p.Id;
                }
            });
        }

        int[] before = Servers().ToArray();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMilliseconds(1)));

        Assert.Empty(Servers().Except(before));
    }

    private static Task SendAsync(Process server, object message, CancellationToken ct) =>
        McpWire.SendAsync(server.StandardInput, message, ct);

    /// <summary>Sends a request and reads its response, and checks that the response carries jsonrpc 2.0.</summary>
    private static async Task<JsonElement> RoundTripAsync(
        Process server, int id, string method, object parameters, CancellationToken ct)
    {
        await SendAsync(server, new { jsonrpc = "2.0", id, method, @params = parameters }, ct);
        return await McpWire.ReadResponseAsync(
            server.StandardOutput, id, method, ct, checkEnvelope: root => Assert.Equal("2.0", root.GetProperty("jsonrpc").GetString()));
    }

    private static Task<string> DrainStderrAsync(Process server, Task<string> stderrTask) =>
        McpWire.DrainStderrAsync(server, stderrTask);
}
