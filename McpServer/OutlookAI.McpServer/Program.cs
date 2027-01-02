// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using ModelContextProtocol.Server;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer;
using OutlookAI.McpServer.Tools;

// Setup's own start, right after an install or an update: everything up to the list of tools, which loads the files an
// ordinary start waits for, and nothing else. It answers nobody and removes no old copy of a contact, because setup may run
// for another Windows account than the one that chats. OutlookAI.RuntimeSetup's ServerWarmUp says what it is for.
if (args is [AddInServerContract.WarmUpSwitch])
{
    using IHost warmed = ServerHost.CreateBuilder().Build();
    _ = warmed.Services.GetRequiredService<IOptions<McpServerOptions>>().Value;
    return;
}

// stdout carries the MCP JSON-RPC stream, so all logging goes to stderr. ServerHost builds the host, without the
// generic host's defaults - ServerHost says why.
HostApplicationBuilder builder = ServerHost.CreateBuilder();

// The copies of contacts that are past their 90 days go on a thread of their own, and so does the text of a draft that an
// earlier run left in a file: the start does not wait for the disk, and nothing that goes wrong there reaches it.
_ = Task.Run(MailService.RemoveOldContactCopies);
_ = Task.Run(ComposeDocument.RemoveOldBodies);

// The COM host child holds every Outlook reference this product takes out. It releases them when it exits by itself and
// not when it is terminated, so something has to ask it to. The gateway is a static Lazy in ServerRuntime that no
// container disposes: this finally is where it is asked, through ServerRuntime.ReleaseOutlookResources.
//
// It runs in three cases, which all end with RunAsync returning or throwing:
//   - stdin closes, which is how an MCP stdio server normally ends. The SDK's hosted service then calls
//     IHostApplicationLifetime.StopApplication.
//   - Ctrl-C and SIGTERM, by the default ConsoleLifetime.
//   - an exception leaves the host. It goes on after this has run.
//
// Nothing placed here could run in these:
//   - TerminateProcess, by a client that kills its server and does not close its stdin. The kill-on-close job object then
//     ends the child with what it holds. Measured on a test machine: the next client had Outlook after 0.37 s, also when
//     the one that was killed held a hidden pin Explorer. That Explorer stays until the last session out closes it.
//   - a stack overflow, a FailFast, or an unhandled exception on a background thread.
//
// AppDomain.ProcessExit would add only Environment.Exit, which nothing here or in the SDK calls, and it gives a shutdown
// less time than the COM host needs.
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
