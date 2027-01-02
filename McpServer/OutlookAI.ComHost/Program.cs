// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.IO.Pipes;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost
{
    /// <summary>
    /// The COM child process. It exists so that it can be killed.
    /// <para>
    /// Everything that can block on Outlook lives here. A COM call that Outlook does not answer cannot be cancelled, and
    /// releasing its objects is a call into the same Outlook, so the only way to get the thread back is to end the process
    /// that holds it. So nothing in here limits a COM call; the parent does, from outside. See McpServer/Docs/com-host.md.
    /// </para>
    /// </summary>
    internal static class Program
    {
        private static async Task<int> Main(string[] args)
        {
            string? pipeName = Environment.GetEnvironmentVariable(ComHostProtocol.PipeNameVariable);
            if (string.IsNullOrWhiteSpace(pipeName))
            {
                await Console.Error
                    .WriteLineAsync($"{ComHostProtocol.PipeNameVariable} is not set. This process is started by OutlookAI.McpServer, not directly.")
                    .ConfigureAwait(false);
                return 2;
            }

            bool allowStartingOutlook = !args.Contains("--no-autostart", StringComparer.OrdinalIgnoreCase);

            using CancellationTokenSource shutdown = new CancellationTokenSource();
            WatchParent(shutdown);

            using NamedPipeClientStream pipe = new NamedPipeClientStream(
                ".", pipeName, PipeDirection.InOut, PipeOptions.Asynchronous);

            try
            {
                await pipe.ConnectAsync(ConnectTimeoutMs, shutdown.Token).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync($"Could not connect to the supervising pipe: {ex.Message}").ConfigureAwait(false);
                return 3;
            }

            using ComGateway gateway = new ComGateway(allowStartingOutlook);
            IOutlookSession session = GatewayRoutingProxy.Create(gateway);
            ComHostServer server = new ComHostServer(pipe, session, typeof(IOutlookSession));

            // So that the parent drops what it remembers of this Outlook at once, and not at its next call.
            gateway.OutlookGone += () => _ = server.SendEventAsync(ComHostEvents.OutlookGone);

            try
            {
                await server.ServeAsync(shutdown.Token).ConfigureAwait(false);
                return 0;
            }
            catch (OperationCanceledException)
            {
                return 0;
            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync($"COM host terminated: {ex}").ConfigureAwait(false);
                return 1;
            }
            finally
            {
                // Test seam: does nothing unless OUTLOOKAI_COMHOST_EXIT_DELAY_MS is set. It waits here, before the gateway
                // is disposed, because that is where a slow release of Outlook spends its time.
                ComHostFaultInjection.ApplyExitDelay();
            }
        }

        /// <summary>
        /// How long the child waits for the parent's pipe. The parent may allow less, and it is the side that ends the
        /// child, so only the ceiling is needed here.
        /// </summary>
        private const int ConnectTimeoutMs = ComOperationBudgets.HandshakeBudgetMs;

        /// <summary>
        /// Lets the child end when its parent is gone, for when the job object that does it could not be made. It is
        /// noticed between two calls: a child that is inside a call that hangs is ended by the job object alone.
        /// </summary>
        private static void WatchParent(CancellationTokenSource shutdown)
        {
            string? raw = Environment.GetEnvironmentVariable(ComHostProtocol.ParentPidVariable);
            if (!int.TryParse(raw, out int parentPid))
            {
                return;
            }

            try
            {
                Process parent = Process.GetProcessById(parentPid);
                parent.EnableRaisingEvents = true;
                parent.Exited += (_, _) =>
                {
                    try
                    {
                        shutdown.Cancel();
                    }
                    catch (ObjectDisposedException)
                    {
                        // Already shutting down.
                    }
                };

                if (parent.HasExited)
                {
                    shutdown.Cancel();
                }
            }
            catch (ArgumentException)
            {
                shutdown.Cancel();
            }
            catch (InvalidOperationException)
            {
                shutdown.Cancel();
            }
        }
    }
}
