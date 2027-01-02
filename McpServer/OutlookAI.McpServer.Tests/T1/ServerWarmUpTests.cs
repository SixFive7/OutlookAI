// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr


using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's one start of the mail server (<see cref="ServerWarmUp"/>), with a program compiled here in the server's place and
/// under its name: what is started, how, how long setup waits and what its log says. What the server itself does with the
/// switch is in <c>T3.ServerWarmUpStdioTests</c>.
/// </summary>
public sealed class ServerWarmUpTests : IClassFixture<ServerWarmUpTests.StandIn>
{
    private const string What = "The mail server's first start, made by setup: ";

    /// <summary>A program under the server's name that notes how it was started, waits for a file when it is told to, and exits with the code it is given.</summary>
    public sealed class StandIn : IDisposable
    {
        private const string Source = """
            using System;
            using System.IO;
            using System.Threading;
            class Program
            {
                static int Main(string[] args)
                {
                    string own = AppDomain.CurrentDomain.BaseDirectory;
                    string[] orders = File.ReadAllText(Path.Combine(own, "orders.txt")).Split(' ');
                    for (int i = 0; orders[1] == "waits" && i < 1200 && !File.Exists(Path.Combine(own, "go-on.txt")); i++)
                        Thread.Sleep(50);
                    File.WriteAllText(Path.Combine(own, "ended.txt"), string.Join(",", args) + "|" + Environment.CurrentDirectory);
                    return int.Parse(orders[0]);
                }
            }
            """;

        public StandIn()
        {
            Directory.CreateDirectory(Folder);
            string source = Path.Combine(_root, "standin.cs");
            File.WriteAllText(source, Source);
            ClaudeCliStandIn.Compile(source, Executable);
        }

        private readonly string _root = Path.Combine(Path.GetTempPath(), "OutlookAI-ServerWarmUpTests-" + Guid.NewGuid().ToString("N"));

        public string Executable => Path.Combine(_root, McpClientRegistrar.InstalledServerRelativePath);

        public string Folder => Path.GetDirectoryName(Executable)!;

        /// <summary>Written last of all, so that it says that the program was left to end.</summary>
        public string Ended => Path.Combine(Folder, "ended.txt");

        public void Order(string exitCodeAndWhetherItWaits)
        {
            File.WriteAllText(Path.Combine(Folder, "orders.txt"), exitCodeAndWhetherItWaits);
            File.Delete(Ended);
        }

        /// <summary>Lets one that waits go on to its end.</summary>
        public void GoOn() => File.WriteAllText(Path.Combine(Folder, "go-on.txt"), string.Empty);

        public void Dispose() => ScratchFiles.TryDeleteTree(_root);
    }

    private readonly StandIn _standIn;

    public ServerWarmUpTests(StandIn standIn) => _standIn = standIn;

    [Fact]
    public void TheServerGetsTheOneArgument_InItsOwnFolder()
    {
        _standIn.Order("0 ends");

        using ServerWarmUp warmUp = ServerWarmUp.Start(_standIn.Executable);

        Assert.Matches("^" + What + @"done in \d+\.\d s\.$", warmUp.Outcome(TimeSpan.FromMinutes(1)));
        Assert.Equal("--warm-up|" + _standIn.Folder, File.ReadAllText(_standIn.Ended), ignoreCase: true);
    }

    /// <summary>Setup's log names the code; what the server itself had to say stands above it, because it writes where setup's helper does.</summary>
    [Fact]
    public void AFailureIsSaid()
    {
        _standIn.Order("3 ends");

        using ServerWarmUp warmUp = ServerWarmUp.Start(_standIn.Executable);

        Assert.Matches("^" + What + @"failed after \d+\.\d s, with code 3\.$", warmUp.Outcome(TimeSpan.FromMinutes(1)));
    }

    [Fact]
    public void SetupGoesOnWithoutIt_AndItEndsByItself()
    {
        _standIn.Order("0 waits");

        using (ServerWarmUp warmUp = ServerWarmUp.Start(_standIn.Executable))
        {
            Assert.Matches("^" + What + @"not done after \d+\.\d s\. Setup goes on, and it ends by itself\.$", warmUp.Outcome(TimeSpan.FromSeconds(1)));
            Assert.False(File.Exists(_standIn.Ended));
        }

        _standIn.GoOn();
        Assert.True(SpinWait.SpinUntil(() => File.Exists(_standIn.Ended), TimeSpan.FromMinutes(1)));
    }

    [Fact]
    public void NoOtherProgramIsStarted_AndAMissingOneIsSaid()
    {
        string other = Path.Combine(_standIn.Folder, "other.exe");
        File.Copy(_standIn.Executable, other, overwrite: true);

        foreach (string refused in new[] { other, Path.GetFileName(_standIn.Executable), Path.Combine(_standIn.Folder, "nowhere", Path.GetFileName(_standIn.Executable)) })
        {
            using ServerWarmUp warmUp = ServerWarmUp.Start(refused);
            Assert.Equal(What + "not made: the program is not there.", warmUp.Outcome(TimeSpan.Zero));
        }
    }

    /// <summary>Half of the 30 s that Claude Code gives a server to start.</summary>
    [Fact]
    public void TheWaitIsFifteenSeconds()
    {
        Assert.Equal(TimeSpan.FromSeconds(15), ServerWarmUp.WaitAfterTheRest);
    }
}
