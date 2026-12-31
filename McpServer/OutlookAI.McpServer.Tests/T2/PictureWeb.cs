// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A place on the web with one picture, on this machine alone: a listener on the loopback address, which needs no right that
/// the test's account does not have. The picture can be taken away and put back.
/// </summary>
internal sealed class PictureWeb : IDisposable
{
    private readonly TcpListener _listener = new(IPAddress.Loopback, 0);
    private readonly CancellationTokenSource _end = new();
    private readonly byte[] _picture;

    internal PictureWeb(byte[] png)
    {
        _picture = png;
        _listener.Start();
        _ = Task.Run(Listen);
    }

    /// <summary>The picture's address.</summary>
    internal string Address => "http://127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port.ToString(CultureInfo.InvariantCulture) + "/photo.png";

    /// <summary>Whether the picture is no longer there.</summary>
    internal bool Gone { get; set; }

    public void Dispose()
    {
        _end.Cancel();
        _listener.Stop();
        _end.Dispose();
    }

    private async Task Listen()
    {
        while (!_end.IsCancellationRequested)
        {
            try
            {
                TcpClient client = await _listener.AcceptTcpClientAsync(_end.Token);
                _ = Task.Run(() => Answer(client));
            }
            catch (Exception ex) when (ex is OperationCanceledException or SocketException or ObjectDisposedException)
            {
                return;
            }
        }
    }

    private async Task Answer(TcpClient client)
    {
        using (client)
        {
            try
            {
                NetworkStream stream = client.GetStream();
                var head = new StringBuilder();
                byte[] buffer = new byte[8192];
                while (!head.ToString().Contains("\r\n\r\n", StringComparison.Ordinal))
                {
                    int read = await stream.ReadAsync(buffer, _end.Token);
                    if (read == 0)
                    {
                        return;
                    }

                    _ = head.Append(Encoding.Latin1.GetString(buffer, 0, read));
                }

                bool gone = Gone;
                byte[] body = gone ? Array.Empty<byte>() : _picture;
                await stream.WriteAsync(
                    Encoding.Latin1.GetBytes(
                        "HTTP/1.1 " + (gone ? "404 Not Found" : "200 OK") + "\r\nContent-Type: image/png\r\nCache-Control: no-store\r\nConnection: close\r\nContent-Length: "
                        + body.Length.ToString(CultureInfo.InvariantCulture) + "\r\n\r\n"),
                    _end.Token);
                if (head.ToString().StartsWith("GET", StringComparison.Ordinal))
                {
                    await stream.WriteAsync(body, _end.Token);
                }
            }
            catch (Exception ex) when (ex is IOException or SocketException or ObjectDisposedException or OperationCanceledException)
            {
                // Who asked went away, or the test is over.
            }
        }
    }
}
