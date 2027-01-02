// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Net.Http;
using System.Text.Json;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One mail as the guest's mail sink stored it: its id there and the raw message Outlook handed over.</summary>
internal sealed record SinkMail(string Id, byte[] Raw);

/// <summary>
/// Reads each mail as it left Outlook, from the guest's own mail sink (Inbucket, <c>Testbed/MEDIA.md</c>) over its
/// loopback web interface. Outlook's POP3 account takes the mail out of the sink again within a second or so, and what
/// Outlook then shows is its own reading of it; so a thread asks the sink for new mail every few milliseconds from
/// before a send until the mail is in hand. It only reads: it lists the hub's mailbox and reads messages, and deletes nothing.
/// </summary>
internal sealed class SinkWatch : IDisposable
{
    private const int PollMs = 5;

    private readonly HttpClient _http = new() { BaseAddress = new Uri("http://127.0.0.1:9000/"), Timeout = TimeSpan.FromSeconds(5) };
    private readonly string _mailbox;
    private readonly object _gate = new();
    private readonly HashSet<string> _known = new(StringComparer.Ordinal);
    private readonly Queue<SinkMail> _taken = new();
    private readonly ManualResetEventSlim _armed = new(false);
    private readonly AutoResetEvent _arrived = new(false);
    private readonly Thread _thread;
    private volatile bool _stop;
    private int _missed;
    private string? _lastFailure;

    /// <param name="address">The hub's address; the sink files its mail under the part before the at sign, in lower case.</param>
    public SinkWatch(string address)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        _mailbox = Uri.EscapeDataString(address.Split('@')[0].ToLowerInvariant());
        _thread = new Thread(Loop) { IsBackground = true, Name = "Wire.SinkWatch" };
        _thread.Start();
    }

    /// <summary>Mails the sink listed and no longer had when they were asked for: Outlook took them first.</summary>
    public int Missed => Volatile.Read(ref _missed);

    /// <summary>What the last failed request to the sink met, for a failure's text.</summary>
    public string? LastFailure => Volatile.Read(ref _lastFailure);

    /// <summary>Takes what the sink holds now for known, and watches from here on.</summary>
    public void Arm()
    {
        IReadOnlyList<string> now = List();
        lock (_gate)
        {
            _known.UnionWith(now);
            _taken.Clear();
        }

        _armed.Set();
    }

    /// <summary>The next mail that came in since <see cref="Arm"/>, or null when none did within <paramref name="budget"/>.</summary>
    public SinkMail? Take(TimeSpan budget)
    {
        LiveWaitBudget wait = LiveWaitBudget.Of(budget);
        while (true)
        {
            lock (_gate)
            {
                if (_taken.Count > 0)
                {
                    return _taken.Dequeue();
                }
            }

            if (!wait.HasTimeLeft)
            {
                return null;
            }

            _arrived.WaitOne(100);
        }
    }

    /// <summary>Stops watching until the next <see cref="Arm"/>.</summary>
    public void Rest() => _armed.Reset();

    public void Dispose()
    {
        _stop = true;
        _armed.Set();
        _thread.Join(TimeSpan.FromSeconds(10));
        _http.Dispose();
        _armed.Dispose();
        _arrived.Dispose();
    }

    private void Loop()
    {
        while (!_stop)
        {
            _armed.Wait();
            if (_stop)
            {
                return;
            }

            try
            {
                foreach (string id in List())
                {
                    lock (_gate)
                    {
                        if (!_known.Add(id))
                        {
                            continue;
                        }
                    }

                    using HttpResponseMessage answer = _http.GetAsync(new Uri("api/v1/mailbox/" + _mailbox + "/" + Uri.EscapeDataString(id) + "/source", UriKind.Relative)).GetAwaiter().GetResult();
                    if (!answer.IsSuccessStatusCode)
                    {
                        Interlocked.Increment(ref _missed);
                        Volatile.Write(ref _lastFailure, "the source of a listed mail answered " + (int)answer.StatusCode);
                        continue;
                    }

                    byte[] raw = answer.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                    lock (_gate)
                    {
                        _taken.Enqueue(new SinkMail(id, raw));
                    }

                    _arrived.Set();
                }
            }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException or InvalidOperationException)
            {
                Volatile.Write(ref _lastFailure, ex.GetType().Name + ": " + ex.Message);
            }

            Thread.Sleep(PollMs);
        }
    }

    private List<string> List()
    {
        string json = _http.GetStringAsync(new Uri("api/v1/mailbox/" + _mailbox, UriKind.Relative)).GetAwaiter().GetResult();
        using JsonDocument document = JsonDocument.Parse(json);
        List<string> ids = new();
        if (document.RootElement.ValueKind == JsonValueKind.Array)
        {
            foreach (JsonElement entry in document.RootElement.EnumerateArray())
            {
                if (entry.TryGetProperty("id", out JsonElement id) && id.GetString() is string value)
                {
                    ids.Add(value);
                }
            }
        }

        return ids;
    }
}
