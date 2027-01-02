// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.IO.Pipes;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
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
        private static async Task<int> Main()
        {
            string? pipeName = Environment.GetEnvironmentVariable(ComHostProtocol.PipeNameVariable);
            if (string.IsNullOrWhiteSpace(pipeName))
            {
                await Console.Error
                    .WriteLineAsync($"{ComHostProtocol.PipeNameVariable} is not set. This process is started by OutlookAI.McpServer, not directly.")
                    .ConfigureAwait(false);
                return 2;
            }

            using CancellationTokenSource shutdown = new CancellationTokenSource();
            WatchParent(shutdown);

            using NamedPipeClientStream pipe = ComHostProtocol.ConnectTo(pipeName);

            try
            {
                await pipe.ConnectAsync(ConnectTimeoutMs, shutdown.Token).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync($"Could not connect to the supervising pipe: {ex.Message}").ConfigureAwait(false);
                return 3;
            }

            using ComGateway gateway = new ComGateway();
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
        /// Ends the child when its parent is gone, for when the job object that does it could not be made. It gets the time
        /// that the parent would have given it to let go of Outlook. A call that hangs in Outlook does not end within that,
        /// and then the process does.
        /// </summary>
        private static void WatchParent(CancellationTokenSource shutdown)
        {
            if (!int.TryParse(Environment.GetEnvironmentVariable(ComHostProtocol.ParentPidVariable), out int parentPid))
            {
                return;
            }

            new Thread(() =>
            {
                try
                {
                    using Process parent = Process.GetProcessById(parentPid);
                    parent.WaitForExit();
                }
                catch (ArgumentException)
                {
                    // It ended before this began.
                }

                try
                {
                    shutdown.Cancel();
                }
                catch (ObjectDisposedException)
                {
                    // The child is ending already.
                }

                Thread.Sleep(ComHostSupervisor.ShutdownExitGraceMilliseconds);
                Process.GetCurrentProcess().Kill();
            })
            {
                IsBackground = true,
            }.Start();
        }
    }
}
