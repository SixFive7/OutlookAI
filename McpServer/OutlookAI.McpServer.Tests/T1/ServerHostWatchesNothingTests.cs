// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Configuration.Memory;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.FileProviders;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Console;
using Microsoft.Extensions.Options;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The server's host has none of the generic host's defaults: it reads and watches no settings file, takes no setting
/// from the environment, writes to no event log, and its content root is its own folder - never the directory it was
/// started in.
/// <para>
/// Every Claude Code session starts its own server with the working directory set to the
/// session's project folder. <c>Host.CreateApplicationBuilder(args)</c> made that folder the
/// content root and watched it, recursively, for changes to <c>appsettings.json</c>, so every
/// file event anywhere in a project cost every server started there - up to 0.9 of a core per
/// copy on the maintainer's machine on 2026-10-04. <see cref="ServerHost"/> has the whole story;
/// <c>T3.ServerWorkingDirectoryCiTests</c> holds the shipped exe to it from the outside.
/// </para>
/// <para>
/// Each host is built with the working directory moved to a scratch folder, because under the
/// test runner the working directory is usually the test assembly's own folder: a content root
/// taken from it would equal <see cref="AppContext.BaseDirectory"/>, and the defect would pass.
/// Moving it is safe here because collections run one at a time (<c>xunit.runner.json</c>), and
/// it is put back before the build returns.
/// </para>
/// </summary>
public sealed class ServerHostWatchesNothingTests
{
    [Fact]
    public void TheContentRoot_IsTheServersOwnFolder_NotTheWorkingDirectory()
    {
        HostApplicationBuilder builder = BuildIn(out string workingDirectory, ServerHost.CreateBuilder);

        Assert.NotEqual(Normalize(AppContext.BaseDirectory), Normalize(workingDirectory), StringComparer.OrdinalIgnoreCase);
        Assert.Equal(Normalize(AppContext.BaseDirectory), Normalize(builder.Environment.ContentRootPath), ignoreCase: true);
        PhysicalFileProvider contentRootFiles = Assert.IsType<PhysicalFileProvider>(builder.Environment.ContentRootFileProvider);
        Assert.Equal(Normalize(AppContext.BaseDirectory), Normalize(contentRootFiles.Root), ignoreCase: true);
    }

    [Fact]
    public void NoSettingComesFromAFileOrTheEnvironment()
    {
        using IHost host = BuildIn(out _, ServerHost.CreateBuilder).Build();

        Assert.All(ProvidersOf(host), p => Assert.IsType<MemoryConfigurationProvider>(p));
    }

    /// <summary>What goes wrong in the server is on stderr, which is where an AI app keeps it, and nowhere else.</summary>
    [Fact]
    public void ItsLogIsStderrAlone()
    {
        using IHost host = BuildIn(out _, ServerHost.CreateBuilder).Build();

        Assert.IsType<ConsoleLoggerProvider>(Assert.Single(host.Services.GetServices<ILoggerProvider>()));
        Assert.Equal(LogLevel.Trace, host.Services.GetRequiredService<IOptions<ConsoleLoggerOptions>>().Value.LogToStandardErrorThreshold);
        Assert.True(host.Services.GetRequiredService<ILogger<ServerHostWatchesNothingTests>>().IsEnabled(LogLevel.Information));
    }

    [Fact]
    public void TheStockBuilder_FailsEveryCheck_SoTheyCanCatchARevert()
    {
        // Host.CreateApplicationBuilder(args) is what Program called before 2026-10-04. If this ever
        // passes the checks above, they no longer tell the server's host from that one.
        using IHost stock = BuildIn(out string workingDirectory, () => Host.CreateApplicationBuilder(Array.Empty<string>())).Build();

        Assert.Equal(Normalize(workingDirectory), Normalize(stock.Services.GetRequiredService<IHostEnvironment>().ContentRootPath), ignoreCase: true);
        Assert.Contains(ProvidersOf(stock).OfType<FileConfigurationProvider>(), f => f.Source.ReloadOnChange);
        Assert.True(stock.Services.GetServices<ILoggerProvider>().Count() > 1);
    }

    private static T BuildIn<T>(out string workingDirectory, Func<T> build)
    {
        string scratch = Path.Combine(Path.GetTempPath(), "OutlookAI-ServerHostTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(scratch);
        string original = Environment.CurrentDirectory;
        try
        {
            Environment.CurrentDirectory = scratch;
            workingDirectory = scratch;
            return build();
        }
        finally
        {
            Environment.CurrentDirectory = original;

            // Nothing is ever written there. A watcher the stock builder put on it is gone with its
            // host; until then Windows only marks the folder for deletion.
            Directory.Delete(scratch, recursive: true);
        }
    }

    private static IEnumerable<IConfigurationProvider> ProvidersOf(IHost host) =>
        ((IConfigurationRoot)host.Services.GetRequiredService<IConfiguration>()).Providers;

    private static string Normalize(string path) => Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
}
