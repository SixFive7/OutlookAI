// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text.Json;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// MCP's JSON-RPC over a server's stdio, written here and not taken from the SDK, so that the stdio tests prove the protocol
/// itself: one message a line, and a response found by its id among the notifications a server may send before it.
/// </summary>
internal static class McpWire
{
    /// <summary>Writes <paramref name="message"/> as one line of JSON and flushes it.</summary>
    internal static async Task SendAsync(StreamWriter stdin, object message, CancellationToken ct)
    {
        string json = JsonSerializer.Serialize(message);
        await stdin.WriteLineAsync(json.AsMemory(), ct);
        await stdin.FlushAsync(ct);
    }

    /// <summary>
    /// The response to request <paramref name="id"/>, read a line at a time from <paramref name="stdout"/>. Blank lines,
    /// notifications and messages with another id are skipped, as MCP allows. <paramref name="checkEnvelope"/> sees the
    /// response before its error is judged. Throws on a JSON-RPC error, and when stdout closes first, then with what
    /// <paramref name="whenClosed"/> returns as the server's stderr.
    /// </summary>
    internal static async Task<JsonElement> ReadResponseAsync(
        StreamReader stdout,
        int id,
        string method,
        CancellationToken ct,
        Func<Task<string>>? whenClosed = null,
        Action<JsonElement>? checkEnvelope = null)
    {
        while (true)
        {
            string? line = await stdout.ReadLineAsync(ct);
            if (line is null)
            {
                string stderr = whenClosed == null ? string.Empty : "\n--- server stderr ---\n" + await whenClosed();
                throw new InvalidOperationException($"Server closed stdout before answering '{method}' (id {id})." + stderr);
            }

            if (string.IsNullOrWhiteSpace(line))
            {
                continue;
            }

            JsonElement root;
            using (JsonDocument doc = JsonDocument.Parse(line))
            {
                root = doc.RootElement.Clone();
            }

            if (!root.TryGetProperty("id", out JsonElement idProp)
                || idProp.ValueKind != JsonValueKind.Number
                || idProp.GetInt32() != id)
            {
                continue; // notification or unrelated message
            }

            checkEnvelope?.Invoke(root);
            if (root.TryGetProperty("error", out JsonElement error))
            {
                throw new InvalidOperationException($"JSON-RPC error response for '{method}' (id {id}): {error.GetRawText()}");
            }

            return root;
        }
    }

    /// <summary>
    /// What the server wrote to stderr. The process tree is ended first when it still runs, and the read gets up to ten
    /// seconds. When that fails the answer says so, so that the failure it was read for is the one that is shown.
    /// </summary>
    internal static async Task<string> DrainStderrAsync(Process server, Task<string> stderrTask)
    {
        try
        {
            if (!server.HasExited)
            {
                server.Kill(entireProcessTree: true);
            }

            return await stderrTask.WaitAsync(TimeSpan.FromSeconds(10));
        }
        catch (Exception drainEx)
        {
            return $"<stderr unavailable: {drainEx.GetType().Name}>";
        }
    }
}
