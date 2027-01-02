// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;

using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's run of the helper that sets up the mail server's .NET runtime, where setup could not, with a program
/// compiled here in the helper's place and under its name: what may be started, how, and what a person reads of its
/// answer. When it runs is <see cref="McpClientReconcilerTests"/>'.
/// </summary>
public sealed class RuntimeSetupToolTests : IClassFixture<RuntimeSetupToolTests.StandIn>
{
    /// <summary>A program under the helper's name that notes how it was started, waits for a file when it is told to, and exits with the code it is given.</summary>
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
                    File.WriteAllText(Path.Combine(own, "started.txt"), args.Length + "|" + Environment.CurrentDirectory);
                    string[] orders = File.ReadAllText(Path.Combine(own, "orders.txt")).Split(' ');
                    for (int i = 0; orders[1] == "waits" && i < 1200 && !File.Exists(Path.Combine(own, "go-on.txt")); i++)
                        Thread.Sleep(50);
                    return int.Parse(orders[0]);
                }
            }
            """;

        public StandIn()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Executable)!);
            string source = Path.Combine(InstallDir, "standin.cs");
            File.WriteAllText(source, Source);
            ClaudeCliStandIn.Compile(source, Executable);
        }

        public string InstallDir { get; } = Path.Combine(Path.GetTempPath(), "OutlookAI-RuntimeSetupToolTests-" + Guid.NewGuid().ToString("N"));

        public string Executable => RuntimeSetupTool.PathUnder(InstallDir);

        public string Started => Path.Combine(Path.GetDirectoryName(Executable)!, "started.txt");

        public void Order(int exitCode, bool waits = false)
        {
            File.WriteAllText(Path.Combine(Path.GetDirectoryName(Executable)!, "orders.txt"), exitCode.ToString(CultureInfo.InvariantCulture) + (waits ? " waits" : " ends"));
            File.Delete(Started);
        }

        /// <summary>Lets one that waits go on to its end.</summary>
        public void GoOn() => File.WriteAllText(Path.Combine(Path.GetDirectoryName(Executable)!, "go-on.txt"), string.Empty);

        public void Dispose() => ScratchFiles.TryDeleteTree(InstallDir);
    }

    private readonly StandIn _standIn;

    public RuntimeSetupToolTests(StandIn standIn) => _standIn = standIn;

    [Fact]
    public void TheHelperOfTheInstallRunsWithoutArguments_InItsOwnFolder()
    {
        _standIn.Order(0);

        Assert.Null(RuntimeSetupTool.Run(_standIn.Executable, TimeSpan.FromMinutes(1)));

        Assert.Equal(Path.Combine(_standIn.InstallDir, "RuntimeSetup", "OutlookAI.RuntimeSetup.exe"), _standIn.Executable);
        Assert.Equal("0|" + Path.GetDirectoryName(_standIn.Executable), File.ReadAllText(_standIn.Started), ignoreCase: true);
    }

    [Theory]
    [InlineData(PrivateRuntime.ExitCode.DownloadFailed, "The runtime could not be downloaded.")]
    [InlineData(PrivateRuntime.ExitCode.PackageRejected, "The download was not the file Microsoft publishes, so it was not used.")]
    [InlineData(PrivateRuntime.ExitCode.UnpackFailed, "The runtime could not be unpacked.")]
    [InlineData(PrivateRuntime.ExitCode.SwapFailed, "The runtime could not be put in place.")]
    [InlineData(PrivateRuntime.ExitCode.NoRoom, "There is no room for the runtime on the disk.")]
    [InlineData(PrivateRuntime.ExitCode.Failed, "Setting up the runtime failed, and the log says why.")]
    [InlineData(PrivateRuntime.ExitCode.BadArguments, "Setting it up failed (code 2).")]
    public void EachFailureOfTheHelpersIsOneSentence(PrivateRuntime.ExitCode code, string said)
    {
        _standIn.Order((int)code);

        string? sentence = RuntimeSetupTool.Run(_standIn.Executable, TimeSpan.FromMinutes(1));

        Assert.Equal(said, sentence);
        Assert.Contains(sentence + " OutlookAI fetches it", ServerDotnetRuntime.MissingText(sentence), StringComparison.Ordinal);
    }

    [Fact]
    public void ARunThatDoesNotEndIsLetBe()
    {
        // A stand-in of its own: it still runs when this test has its answer, and the other tests give theirs new orders.
        using var standIn = new StandIn();
        standIn.Order(0, waits: true);

        string? sentence = RuntimeSetupTool.Run(standIn.Executable, TimeSpan.FromSeconds(1));

        Process[] left = Process.GetProcessesByName(Path.GetFileNameWithoutExtension(standIn.Executable));
        try
        {
            Assert.StartsWith("The last try was not done within", sentence, StringComparison.Ordinal);
            Assert.Contains(left, process => string.Equals(process.MainModule?.FileName, standIn.Executable, StringComparison.OrdinalIgnoreCase));
        }
        finally
        {
            standIn.GoOn();
            foreach (Process process in left)
                using (process)
                    process.WaitForExit(30_000);
        }
    }

    [Fact]
    public void NoOtherProgramIsStarted_AndAMissingOneIsSaid()
    {
        string other = Path.Combine(_standIn.InstallDir, "other.exe");
        File.Copy(_standIn.Executable, other, overwrite: true);

        Assert.False(RuntimeSetupTool.MayStart(other));
        Assert.False(RuntimeSetupTool.MayStart(RuntimeSetupTool.FileName));
        Assert.False(RuntimeSetupTool.MayStart(Path.Combine("RuntimeSetup", RuntimeSetupTool.FileName)));
        Assert.True(RuntimeSetupTool.MayStart(_standIn.Executable));
        foreach (string refused in new[] { other, RuntimeSetupTool.PathUnder(Path.Combine(_standIn.InstallDir, "nowhere")) })
            Assert.Equal("The program that fetches it is missing from OutlookAI's own folder.", RuntimeSetupTool.Run(refused, TimeSpan.FromMinutes(1)));
    }

    /// <summary>Setup and the add-in can both start the helper: the second waits for the first, and then finds the runtime there.</summary>
    [Fact]
    public void TwoRunsOfTheHelperNeverWorkAtOnce()
    {
        string root = Path.Combine(_standIn.InstallDir, "claim", ServerDotnetRuntime.FolderName);
        foreach (string file in new[]
        {
            Path.Combine("host", "fxr", ServerDotnetRuntime.Version, "hostfxr.dll"),
            Path.Combine("shared", "Microsoft.NETCore.App", ServerDotnetRuntime.Version, "System.Private.CoreLib.dll"),
        })
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.Combine(root, file))!);
            File.WriteAllText(Path.Combine(root, file), "x");
        }

        using var held = new ManualResetEventSlim();
        using var letGo = new ManualResetEventSlim();
        var first = new Thread(() =>
        {
            using (ProcessClaim.Take(PrivateRuntime.ClaimName, TimeSpan.FromSeconds(30)))
            {
                held.Set();
                letGo.Wait(TimeSpan.FromSeconds(60));
            }
        });
        first.Start();
        Assert.True(held.Wait(TimeSpan.FromSeconds(30)));

        PrivateRuntime.ExitCode code = PrivateRuntime.ExitCode.Failed;
        var second = new Thread(() => code = PrivateRuntime.Run(null, root));
        second.Start();
        Assert.False(second.Join(TimeSpan.FromSeconds(2)), "the second run did not wait");
        Assert.False(File.Exists(PrivateRuntime.LogPath(root)));
        Assert.Null(ProcessClaim.Take(PrivateRuntime.ClaimName, TimeSpan.Zero));

        letGo.Set();
        Assert.True(second.Join(TimeSpan.FromSeconds(30)), "the second run still waits");
        first.Join();
        Assert.Equal(PrivateRuntime.ExitCode.Ready, code);
        Assert.Contains("already installed", File.ReadAllText(PrivateRuntime.LogPath(root)), StringComparison.Ordinal);
    }
}
