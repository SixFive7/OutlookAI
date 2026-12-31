// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;

namespace OutlookAI.McpServer;

/// <summary>
/// The server's generic host, built without the generic host's own defaults: no settings file, no setting from the
/// environment or the command line, no Windows event log. The server uses none of them, and they cost it twice.
/// <para>
/// <b>They watched the project folder.</b> <c>Host.CreateApplicationBuilder(args)</c> reads
/// <c>appsettings.json</c> from the current directory and watches that directory, with all below it, for changes to the
/// file. Every Claude Code session starts this server in the session's project folder, so every file created, changed or
/// deleted anywhere in a project cost each server a check, and every renamed directory a walk of the whole renamed tree.
/// Measured on the maintainer's machine on 2026-10-04, against 3.1.0.325: up to 0.9 of a core per server, and 2.39 cores
/// across all of them in two minutes while he saw lag.
/// </para>
/// <para>
/// <b>They made the first start slower.</b> They are program files more, which the server loads one after the other, and
/// after an update or a restart of Windows the virus scanner reads each one while the server waits. Measured on a test
/// machine on 2026-12-29 (<c>Docs/live-tier-on-the-vm.md</c> 4.19): without them the first start after an update took 5.0
/// to 5.3 s instead of 6.0 to 12.0, the first one after a restart of Windows with every processor busy twice over 8.8 to
/// 14.4 s instead of 19.2 to 26.4, and any later one 0.5 s instead of 0.7 to 1.1.
/// </para>
/// <para>
/// Without them the content root is the server's own folder, whatever directory it is started in.
/// <c>T1.ServerHostWatchesNothingTests</c> builds the host through this method and pins all of it;
/// <c>T3.ServerWorkingDirectoryCiTests</c> starts the shipped exe in a scratch folder and holds
/// its CPU time to a burst of file activity there.
/// </para>
/// </summary>
internal static class ServerHost
{
    /// <summary>Everything <c>Program</c> runs, short of running it.</summary>
    internal static HostApplicationBuilder CreateBuilder()
    {
        HostApplicationBuilder builder = Host.CreateEmptyApplicationBuilder(settings: null);

        // stdout carries the MCP JSON-RPC stream; ALL logging must go to stderr.
        builder.Logging.AddConsole(options => options.LogToStandardErrorThreshold = LogLevel.Trace);

        builder.Services
            .AddMcpServer(options => options.ServerInstructions = ServerMetadata.Instructions)
            .WithStdioServerTransport()
            .WithToolsFromAssembly()

            // Retired arguments (Q135 (i), 260) are refused, never ignored: see Tools.RetiredArguments. And every
            // tool answers within 45 s, its work going on behind the answer when that takes longer (265): see
            // Tools.RunningCalls.
            .WithRequestFilters(filters => filters
                .AddCallToolFilter(Tools.RetiredArguments.Filter)
                .AddCallToolFilter(Tools.RunningCalls.Shared.Filter));

        return builder;
    }
}
