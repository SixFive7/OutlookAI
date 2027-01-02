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
/// from the environment, writes to no event log, and its content root is its own folder, not the directory it was
/// started in.
/// <para>
/// Every Claude Code session starts its own server in the session's project folder. With the defaults, each server would
/// watch that folder and all below it for <c>appsettings.json</c>, and every file event in a project would cost processor
/// time in every server started there. <c>T3.ServerWorkingDirectoryCiTests</c> asks the same of the shipped program from
/// the outside.
/// </para>
/// <para>
/// Each host is built with the working directory moved to a scratch folder. Under the test runner the working directory is
/// usually the test assembly's own folder, which is <see cref="AppContext.BaseDirectory"/> too, so a content root taken from
/// the working directory would pass. Moving it is safe because collections run one at a time (<c>xunit.runner.json</c>), and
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
        // The generic host with its defaults. If it passed the checks above, they would not tell the server's host from it.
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
