// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Net.Sockets;
using System.Text;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where the local mail sink of a test machine is: the mail server on the guest itself that takes what a test sends and
/// hands it back. A machine whose settings have none sends through a real mail server, and every check here then does
/// nothing.
/// </summary>
public sealed class MailSinkSettings
{
    /// <summary>Host the sink accepts submissions on: the machine itself.</summary>
    public string SubmitHost { get; set; } = "127.0.0.1";

    /// <summary>Port the sink accepts submissions on.</summary>
    public int SubmitPort { get; set; } = 25;

    /// <summary>Host the sink serves delivered mail back from.</summary>
    public string RetrieveHost { get; set; } = "127.0.0.1";

    /// <summary>Port the sink serves delivered mail back from (POP3).</summary>
    public int RetrievePort { get; set; } = 110;

    /// <summary>
    /// How long a check waits for each listener. Short: the sink is on the machine itself, so a connect that is not
    /// instant will not come.
    /// </summary>
    public int ConnectTimeoutMs { get; set; } = 2000;

    public bool IsComplete
        => !string.IsNullOrWhiteSpace(SubmitHost) && SubmitPort > 0
            && !string.IsNullOrWhiteSpace(RetrieveHost) && RetrievePort > 0;
}

/// <summary>
/// Checks that the local mail sink is there before a live test sends anything into it.
/// <para>
/// A test guest is offline. Without a sink that hands the mail back, a mail sent there stays in the Outbox, and the
/// sweep at the end of every run looks there too: each run that sends would fail on an item that nothing can remove.
/// The sweep keeps the Outbox, because that is where a mail that should not have been sent shows first.
/// </para>
/// <para>
/// The sink is Inbucket 3.1.1 (MIT) and no code of this repository. A POP3 server of our own would go wrong now and
/// then against Outlook: a body line that starts with a period, message ids that change, sizes that do not add up.
/// Inbucket accepts a login without a password and shows each login only its own mailbox. <c>Testbed/MEDIA.md</c>
/// records it; <c>Testbed/guest/Install-MailSink.ps1</c> installs it and sends a mail through it and back.
/// </para>
/// <para>
/// Checked are three things. Both ports accept a connection: a sink that does not run looks like a fault in the code
/// once the mail is in the Outbox. Each port greets in its own protocol, SMTP with <c>220</c> and POP3 with <c>+OK</c>:
/// another program on the port, or the two ports swapped, would show later as a wait of minutes that names nothing. And
/// the Outbox is empty: mail left there by an earlier run would be blamed on this one.
/// </para>
/// <para>
/// Not checked is a mail there and back. This code cannot tell how the sink divides its mailboxes, and a sink that
/// shows every login every mail would hand the trial mail to the test mailbox. The installer's <c>-Verify</c> does that
/// check, with mailboxes that no account reads.
/// </para>
/// </summary>
public static class LiveMailSink
{
    private static readonly object Gate = new();
    private static bool _checked;
    private static volatile bool _nudgeWhileWaiting;

    /// <summary>
    /// Whether a wait for mail keeps asking Outlook to deliver. Only on a machine with a sink: with a real mail server
    /// Outlook needs no prompting. One value for the whole process, because the helpers that wait have no settings.
    /// </summary>
    internal static bool NudgeWhileWaiting => _nudgeWhileWaiting;

    /// <summary>
    /// Checks that the sink answers, or throws an error that names the repair. Does nothing when the settings have no
    /// sink. Once it has passed it is not done again in this process.
    /// </summary>
    public static void EnsureReachable(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        lock (Gate)
        {
            if (_checked)
            {
                return;
            }

            MailSinkSettings? sink = settings.MailSink;
            if (sink == null)
            {
                _checked = true;
                return;
            }

            _nudgeWhileWaiting = true;

            (bool reachable, string message) = Probe(sink);
            Console.WriteLine("[sink] " + message);
            if (!reachable)
            {
                throw new InvalidOperationException(message);
            }

            (bool speaking, string greetings) = ProbeGreetings(sink);
            Console.WriteLine("[sink] " + greetings);
            if (!speaking)
            {
                throw new InvalidOperationException(greetings);
            }

            _checked = true;
        }
    }

    /// <summary>
    /// Reads what each port says first and checks that it is the protocol the settings give that port: <c>220</c> for
    /// SMTP, <c>+OK</c> for POP3. It sends no mail and logs in nowhere, and says <c>QUIT</c> after the greeting, so
    /// nothing in the sink changes.
    /// <para>
    /// <see cref="Probe"/> only connects, and another program on the port or the two ports swapped would pass that.
    /// Both ports are read also when the first is wrong, so that the message names every fault.
    /// </para>
    /// </summary>
    internal static (bool Ready, string Message) ProbeGreetings(MailSinkSettings sink)
    {
        ArgumentNullException.ThrowIfNull(sink);
        string? submit = ProbeGreeting(
            sink.SubmitHost, sink.SubmitPort, sink.ConnectTimeoutMs, "submission", "an SMTP greeting (220)", IsSmtpGreeting);
        string? retrieve = ProbeGreeting(
            sink.RetrieveHost, sink.RetrievePort, sink.ConnectTimeoutMs, "retrieval", "a POP3 greeting (+OK)", IsPop3Greeting);
        if (submit == null && retrieve == null)
        {
            return (true, string.Format(
                CultureInfo.InvariantCulture,
                "submission {0}:{1} greets as SMTP and retrieval {2}:{3} as POP3.",
                sink.SubmitHost,
                sink.SubmitPort,
                sink.RetrieveHost,
                sink.RetrievePort));
        }

        return (false,
            "The local mail sink's ports answer, but not with the protocols the 'mailSink' block declares, so "
            + "a send would reach the wrong program or none and sit in the Outbox."
            + (submit ?? string.Empty) + (retrieve ?? string.Empty)
            + " Check what holds those ports and that submitPort and retrievePort are not swapped; on a test "
            + "guest, Testbed/guest/Install-MailSink.ps1 -Verify says which. See the mail-sink section of "
            + "Docs/live-tier-on-the-vm.md.");
    }

    /// <summary>An SMTP greeting is a 220 reply. One of more lines ends on the line with <c>220</c> and a
    /// space.</summary>
    internal static bool IsSmtpGreeting(IReadOnlyList<string> lines)
    {
        ArgumentNullException.ThrowIfNull(lines);
        return lines.Count > 0
            && lines[^1].StartsWith("220", StringComparison.Ordinal)
            && (lines[^1].Length == 3 || lines[^1][3] == ' ');
    }

    /// <summary>A POP3 greeting is a single <c>+OK</c> line (RFC 1939 section 4).</summary>
    internal static bool IsPop3Greeting(IReadOnlyList<string> lines)
    {
        ArgumentNullException.ThrowIfNull(lines);
        return lines.Count == 1 && lines[0].StartsWith("+OK", StringComparison.Ordinal);
    }

    /// <summary>
    /// Connects, reads the greeting (an SMTP one to its last line) and says <c>QUIT</c>. Returns null when the greeting
    /// is the expected one, or else a sentence that says what came. Never throws: the caller reports both ports.
    /// </summary>
    private static string? ProbeGreeting(
        string host, int port, int timeoutMs, string half, string expected, Func<IReadOnlyList<string>, bool> accept)
    {
        try
        {
            using var client = new TcpClient();
            if (!client.ConnectAsync(host, port).Wait(timeoutMs))
            {
                return string.Format(
                    CultureInfo.InvariantCulture, " The {0} port {1}:{2} did not accept a connection within {3} ms.", half, host, port, timeoutMs);
            }

            client.ReceiveTimeout = timeoutMs;
            client.SendTimeout = timeoutMs;
            using NetworkStream stream = client.GetStream();
            using var reader = new StreamReader(stream, Encoding.Latin1);
            using var writer = new StreamWriter(stream, Encoding.Latin1) { NewLine = "\r\n", AutoFlush = true };

            var lines = new List<string>();
            for (int i = 0; i < 10; i++)
            {
                string? line = reader.ReadLine();
                if (line == null)
                {
                    break;
                }

                lines.Add(line);
                bool smtpContinuation = line.Length > 3 && line[3] == '-' && char.IsAsciiDigit(line[0]);
                if (!smtpContinuation)
                {
                    break;
                }
            }

            if (accept(lines))
            {
                // So that the sink's own log shows a clean close. The answer does not matter any more.
                try
                {
                    writer.WriteLine("QUIT");
                    _ = reader.ReadLine();
                }
                catch (IOException)
                {
                }

                return null;
            }

            string first = lines.Count == 0 ? "nothing at all" : "'" + Printable(lines[0]) + "'";
            return string.Format(
                CultureInfo.InvariantCulture,
                " The {0} port {1}:{2} answered {3} where {4} was expected.",
                half,
                host,
                port,
                first,
                expected);
        }
        catch (Exception ex) when (ex is SocketException or AggregateException or ObjectDisposedException or IOException)
        {
            return string.Format(
                CultureInfo.InvariantCulture,
                " Reading the {0} greeting from {1}:{2} failed: {3}.",
                half,
                host,
                port,
                ex.GetBaseException().Message);
        }
    }

    /// <summary>At most 80 characters, with '?' for a control character, for a message somebody reads.</summary>
    private static string Printable(string line)
    {
        var chars = new StringBuilder();
        foreach (char c in line.Length > 80 ? line[..80] : line)
        {
            chars.Append(char.IsControl(c) ? '?' : c);
        }

        return chars.ToString();
    }

    /// <summary>
    /// Connects to both ports and says what it found. Apart from <see cref="EnsureReachable"/>, which passes once per
    /// process, so that a test can ask it again and again. Both ports are tried also when the first fails, so that the
    /// message names every fault.
    /// </summary>
    internal static (bool Reachable, string Message) Probe(MailSinkSettings sink)
    {
        ArgumentNullException.ThrowIfNull(sink);
        string? submit = ProbeListener(sink.SubmitHost, sink.SubmitPort, sink.ConnectTimeoutMs);
        string? retrieve = ProbeListener(sink.RetrieveHost, sink.RetrievePort, sink.ConnectTimeoutMs);
        if (submit == null && retrieve == null)
        {
            return (true, string.Format(
                CultureInfo.InvariantCulture,
                "submission {0}:{1} and retrieval {2}:{3} both answering.",
                sink.SubmitHost,
                sink.SubmitPort,
                sink.RetrieveHost,
                sink.RetrievePort));
        }

        return (false,
            "The local mail sink is not answering, so nothing this run sends can be delivered and every send would "
            + "leave a permanent artifact in the Outbox that the zero-artifact sweep then fails on."
            + (submit ?? string.Empty) + (retrieve ?? string.Empty)
            + " Start the sink service and re-run; see the mail-sink section of "
            + "Docs/live-tier-on-the-vm.md. If this machine has real transport and needs no sink, remove the "
            + "'mailSink' block from the live-test settings.");
    }

    /// <summary>
    /// Fails the run when the Outbox already holds mail. Apart from <see cref="EnsureReachable"/>, because this needs a
    /// COM session and that one has to work before Outlook is started.
    /// <para>
    /// It reports a count and never a subject: what is in an Outbox can be somebody's own unsent mail.
    /// </para>
    /// </summary>
    public static void EnsureOutboxDrained(OutlookComSession session, LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(session);
        ArgumentNullException.ThrowIfNull(settings);
        if (settings.MailSink == null)
        {
            return;
        }

        // Of all stores of the profile; -1 means that they could not be counted. Not knowing counts as unsafe, as it
        // does before Outlook is quit.
        int queued = session.CountOutboxItems();
        if (queued < 0)
        {
            throw new InvalidOperationException(
                "The Outbox item count could not be read, so this run cannot tell an empty Outbox from one holding "
                + "a previous run's undelivered mail. Unknown is unsafe here: if delivery is not happening, the "
                + "zero-artifact sweep at the end will blame this run for the last one's residue.");
        }

        if (queued > 0)
        {
            throw new InvalidOperationException(string.Format(
                CultureInfo.InvariantCulture,
                "The profile's Outbox already holds {0} item(s) before this run started. On a machine with a local "
                + "sink that is the signature of delivery not happening: sends queue, nothing drains them, and the "
                + "residue outlives every teardown. Fix the sink and clear the Outbox before running the tier - "
                + "otherwise this run's zero-artifact sweep will fail on the last run's mail.",
                queued));
        }
    }

    /// <summary>
    /// Asks Outlook to send what is in the Outbox and to fetch what the sink has for it. It may refuse; the wait for
    /// the mail decides. Does nothing when this machine has no sink.
    /// <para>
    /// It has to be asked again during a wait. <c>SendAndReceive</c> does not say when it is done, and it can fetch
    /// before the mail that it sends has reached the sink. After that nothing would ask until Outlook's own schedule,
    /// which is every thirty minutes unless somebody set it otherwise, and no wait here is that long.
    /// </para>
    /// </summary>
    internal static void NudgeDelivery()
    {
        if (!_nudgeWhileWaiting)
        {
            return;
        }

        LiveOutlookTestMailer.RequestDelivery();
    }

    /// <summary>
    /// Connects and disconnects. Returns null when the port answered, or else a sentence that says what did not. Never
    /// throws, because the caller reports both ports.
    /// </summary>
    private static string? ProbeListener(string host, int port, int timeoutMs)
    {
        try
        {
            using var client = new TcpClient();
            if (!client.ConnectAsync(host, port).Wait(timeoutMs))
            {
                return string.Format(
                    CultureInfo.InvariantCulture,
                    " Nothing answered {0}:{1} within {2} ms.",
                    host,
                    port,
                    timeoutMs);
            }

            return null;
        }
        catch (Exception ex) when (ex is SocketException or AggregateException or ObjectDisposedException)
        {
            return string.Format(
                CultureInfo.InvariantCulture,
                " Connecting to {0}:{1} failed: {2}.",
                host,
                port,
                ex.GetBaseException().Message);
        }
    }
}
