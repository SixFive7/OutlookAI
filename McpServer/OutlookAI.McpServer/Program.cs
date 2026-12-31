// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using ModelContextProtocol.Server;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer;
using OutlookAI.McpServer.Tools;

// OutlookAI.McpServer - stdio MCP host (v3.MD section 0.5, Option A).

// Setup's own start, right after an install or an update: everything up to the list of tools, which loads the files an
// ordinary start waits for, and nothing else. It answers nobody and removes no old copy of a contact, because setup may run
// for another Windows account than the one that chats. OutlookAI.RuntimeSetup's ServerWarmUp says what it is for.
if (args is [AddInServerContract.WarmUpSwitch])
{
    using IHost warmed = ServerHost.CreateBuilder().Build();
    _ = warmed.Services.GetRequiredService<IOptions<McpServerOptions>>().Value;
    return;
}

// stdout carries the MCP JSON-RPC stream; ALL logging must go to stderr. ServerHost builds the
// host, without the generic host's defaults - ServerHost says why.
HostApplicationBuilder builder = ServerHost.CreateBuilder();

// The copies of contacts that are past their 90 days go on a thread of their own: the start does not wait for the disk, and
// nothing that goes wrong there reaches it.
_ = Task.Run(MailService.RemoveOldContactCopies);

// WHY THE try/finally, AND WHAT IT DOES NOT COVER.
//
// The COM host child holds every Outlook reference this product takes out, and its only
// release path runs when it exits of its own accord. Something has to ask it to. Nothing
// did: the gateway is a static Lazy in ServerRuntime rather than a DI singleton, so the
// host's own container never disposed it either, and every shutdown reached the child as a
// termination. ServerRuntime.ReleaseOutlookResources is that ask - see its own comment for
// what it buys and what it does not.
//
// COVERED, because all three end with RunAsync returning and this frame unwinding:
//   - stdin closing, which is how an MCP stdio server normally ends. The SDK's hosted
//     service calls IHostApplicationLifetime.StopApplication on EOF; it does not call
//     Environment.Exit, which was checked against the shipped ModelContextProtocol 2.2.0
//     assembly rather than assumed.
//   - Ctrl-C and SIGTERM, via the default ConsoleLifetime.
//   - an exception escaping the host, which then keeps propagating after this runs.
//
// NOT COVERED, and no hook placed here could cover them:
//   - TerminateProcess. A client that kills its server rather than closing its stdin runs
//     no managed code at all; the child dies with it via the kill-on-close job object,
//     holding whatever it held. Measured on the test guest on 2026-09-15, this costs less
//     than it reads: a client terminated while holding Application, NameSpace and a Folder
//     left the next client's connect at 0.37 s, and so did one that also held an unclosed
//     pin Explorer. What survives is the pin Explorer itself, until the last session out
//     closes it (Q118 (a)).
//   - a stack overflow, a FailFast, or an unhandled exception on a background thread. The
//     runtime tears the process down without unwinding.
//
// AppDomain.ProcessExit was considered and rejected: it adds only the Environment.Exit case,
// which nothing in this process or in the SDK does, and it would bring a shutdown budget
// shorter than the grace the COM host needs - a hook that reads as covering the hard exits
// while covering none of them.
try
{
    await builder.Build().RunAsync().ConfigureAwait(false);
}
finally
{
    // Before the release, which closes the way to Outlook: a draft that is made then would have no line in the
    // audit log. Requests that were still open have had their answer by now, so this is about the calls that answered
    // still_running and the ones whose caller had left.
    await RunningCalls.Shared.EndAsync(RunningCalls.EndsWithin).ConfigureAwait(false);
    ServerRuntime.ReleaseOutlookResources();
}
