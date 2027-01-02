// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The process half of <see cref="RegisterAiTool"/>: the pipes, the wait and the exit code. The build VM has no RegisterAI, so a
/// copy of Windows PowerShell named RegisterAI.exe stands in for it (<see cref="RegisterAiStandIn"/>), since the tool starts no
/// program by any other name. Its script goes in as <c>-EncodedCommand</c>, so no quoting stands between the test and what runs.
/// <para>
/// Above all: RegisterAI is never ended here. Ended while it starts an app, it leaves that app suspended for good, so a run
/// whose wait is over is left alone and goes on to its own end.
/// </para>
/// </summary>
public sealed class RegisterAiToolTests : IClassFixture<RegisterAiStandIn>
{
    private readonly string _standIn;

    public RegisterAiToolTests(RegisterAiStandIn standIn)
    {
        _standIn = standIn.Executable;
    }

    private static string[] Script(string script)
    {
        return new[] { "-NoProfile", "-NonInteractive", "-EncodedCommand", Convert.ToBase64String(Encoding.Unicode.GetBytes(script)) };
    }

    [Fact]
    public void TheDocumentArrivesAsUtf8_WithTheExitCodeAndTheRunsOwnVariables()
    {
        var tool = new RegisterAiTool(_standIn, new Dictionary<string, string> { ["REGISTERAI_TEST_MARKER"] = "scratch-home" });
        const string script = "[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); "
            + "[Console]::Out.Write('{\"tool\":\"registerai\",\"schema\":1,\"exitCode\":3,\"home\":\"' + $env:REGISTERAI_TEST_MARKER + '\",\"word\":\"caf' + [char]0xE9 + '\"}'); "
            + "[Console]::Error.Write('said on stderr'); exit 3";

        RegisterAiRun run = tool.Run(Script(script), TimeSpan.FromSeconds(60));

        Assert.Null(run.Failure);
        Assert.False(run.TimedOut);
        Assert.Equal(3, run.ExitCode);
        object? document = JsonTree.Parse(run.Output);
        Assert.Equal("scratch-home", JsonTree.Text(document, "home"));
        Assert.Equal("caf\u00e9", JsonTree.Text(document, "word"));
        Assert.Contains("said on stderr", run.Error, StringComparison.Ordinal);
    }

    [Fact]
    public void ARunPastItsWaitIsAbandoned_NeverEnded_AndGoesOnToItsOwnEnd()
    {
        string folder = Path.Combine(Path.GetTempPath(), "outlookai-abandoned-" + Guid.NewGuid().ToString("N"));
        string goOn = Path.Combine(folder, "go-on.txt");
        string marker = Path.Combine(folder, "marker.txt");
        Directory.CreateDirectory(folder);
        try
        {
            // The stand-in goes on once this test says so, which is after Run is back: a Run that waited for its end would not be.
            string script = "$since = [Diagnostics.Stopwatch]::StartNew(); while (-not (Test-Path -LiteralPath '" + goOn + "')) { if ($since.Elapsed.TotalSeconds -gt 60) { exit 1 }; "
                + "Start-Sleep -Milliseconds 50 }; Set-Content -LiteralPath '" + marker + "' -Value 'ran to its end'";

            RegisterAiRun run = new RegisterAiTool(_standIn).Run(Script(script), TimeSpan.FromMilliseconds(300));

            Assert.True(run.TimedOut);
            Assert.Null(run.ExitCode);
            Assert.Null(run.Failure);
            Assert.False(RegisterAiDocument.TryRead(run, out _, out RegisterAiProblem? problem));
            Assert.Contains("left to finish on its own", problem!.Text, StringComparison.Ordinal);

            // Ended, it would never write the marker; left alone, it does.
            File.WriteAllText(goOn, string.Empty);
            Assert.True(SpinWait.SpinUntil(() => File.Exists(marker), TimeSpan.FromSeconds(30)), "the abandoned run did not get to its end: it was ended");
        }
        finally
        {
            ScratchFiles.TryDeleteTree(folder);
        }
    }

    /// <summary>
    /// An app that RegisterAI starts gets RegisterAI's own pipes, so one that outlives it holds them open and a read to the end
    /// would not end. The document is taken as soon as it is whole, well before the wait for the rest is over.
    /// </summary>
    [Fact]
    public void AChildThatHoldsThePipesOpenDoesNotHoldTheAnswer()
    {
        var tool = new RegisterAiTool(_standIn);
        const string script = "$p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList '-NoProfile','-Command','Start-Sleep -Seconds 15' -NoNewWindow -PassThru; "
            + "[Console]::Out.Write('{\"tool\":\"registerai\",\"schema\":1,\"exitCode\":0,\"child\":' + $p.Id + ',\"saidAt\":\"' + [DateTime]::UtcNow.Ticks + '\"}'); [Console]::Out.Flush(); exit 0";

        RegisterAiRun run = tool.Run(Script(script), TimeSpan.FromSeconds(60));
        long backAt = DateTime.UtcNow.Ticks;

        object? document = JsonTree.Parse(run.Output);
        int? child = JsonTree.Integer(document, "child");
        Process? holder = null;
        try
        {
            Assert.Equal(0, run.ExitCode);
            Assert.NotNull(child);
            try { holder = Process.GetProcessById(child!.Value); }
            catch (ArgumentException) { }
            Assert.True(holder != null, "the child was gone when Run was back, so it held no pipe open");

            // Counted from the document, so that the time PowerShell takes to start does not count.
            TimeSpan waited = TimeSpan.FromTicks(backAt - long.Parse(JsonTree.Text(document, "saidAt")!, CultureInfo.InvariantCulture));
            Assert.True(waited < RegisterAiTool.OutputDrain, "Run came back " + waited + " after the whole document - it waited for a pipe a child still held");
        }
        finally
        {
            // The stand-in's own child, which this test started, so it is ended here; RegisterAI's would be left alone.
            try { holder?.Kill(); }
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception) { }
            holder?.Dispose();
        }
    }

    /// <summary>
    /// A RegisterAI that takes nearly all of the wait has a whole answer too. Its last output has a time of its own to come in,
    /// and not only what is left of the wait, or such an answer would read as cut off.
    /// </summary>
    [Fact]
    public void ARunThatEndsJustBeforeItsWaitStillHandsOverItsLastOutput()
    {
        TimeSpan wait = TimeSpan.FromSeconds(10);
        DateTime ends = DateTime.UtcNow + wait - TimeSpan.FromSeconds(2);
        static string Until(DateTime utc) => "$ms = ([DateTime]::new(" + utc.Ticks + ", 'Utc') - [DateTime]::UtcNow).TotalMilliseconds; if ($ms -gt 0) { Start-Sleep -Milliseconds $ms }; ";

        // The rest comes through the same pipe 3 s after the stand-in has ended: past the wait, within the drain.
        string rest = Until(ends.AddSeconds(3)) + "[Console]::Out.Write(',\"exitCode\":0}')";
        string script = "$null = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -NoNewWindow -PassThru -ArgumentList '"
            + string.Join("','", Script(rest)) + "'; [Console]::Out.Write('{\"tool\":\"registerai\",\"schema\":1'); [Console]::Out.Flush(); " + Until(ends) + "exit 0";

        RegisterAiRun run = new RegisterAiTool(_standIn).Run(Script(script), wait);

        Assert.False(run.TimedOut, "the stand-in was not done within its wait");
        Assert.Equal(0, JsonTree.Integer(JsonTree.Parse(run.Output), "exitCode"));
    }

    [Fact]
    public void AToolThatIsNotThereIsAnAnswer_AndNothingIsLookedForOnPathOrInTheWorkingDirectory()
    {
        RegisterAiRun missing = new RegisterAiTool(@"C:\Users\<user>\nowhere\RegisterAI.exe").Run(new[] { "status" }, TimeSpan.FromSeconds(5));
        RegisterAiRun relative = new RegisterAiTool("RegisterAI.exe").Run(new[] { "status" }, TimeSpan.FromSeconds(5));

        Assert.Contains("is not there", missing.Failure, StringComparison.Ordinal);
        Assert.Contains("is not there", relative.Failure, StringComparison.Ordinal);
        Assert.False(new RegisterAiTool("RegisterAI.exe").Exists);
        Assert.Equal(@"C:\Users\<user>\AppData\Local\OutlookAI\Setup\RegisterAI\RegisterAI.exe", RegisterAiTool.PathUnder(RegisterAiDocuments.InstallDir));
    }

    [Fact]
    public void AnyOtherProgramIsRefused_EvenByItsFullPath_AndNothingIsStarted()
    {
        // powershell.exe is there, by its full path, and is not RegisterAI.exe.
        string marker = Path.Combine(Path.GetTempPath(), "outlookai-refused-" + Guid.NewGuid().ToString("N") + ".txt");
        var tool = new RegisterAiTool(RegisterAiStandIn.PowerShell);

        RegisterAiRun run = tool.Run(Script("Set-Content -LiteralPath '" + marker + "' -Value 'started'"), TimeSpan.FromSeconds(10));

        Assert.False(tool.Exists);
        Assert.Null(run.ExitCode);
        Assert.False(run.TimedOut);
        Assert.Contains("was refused", run.Failure, StringComparison.Ordinal);
        Assert.False(File.Exists(marker), "a program that is not RegisterAI.exe was started");
        Assert.False(RegisterAiDocument.TryRead(run, out _, out RegisterAiProblem? problem));
        Assert.Contains("could not be started", problem!.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"C:\Users\<user>\AppData\Local\OutlookAI\Setup\RegisterAI\RegisterAI.exe", true)]
    [InlineData(@"C:\Tools\registerai.EXE", true)]
    [InlineData(@"\\server\share\RegisterAI\RegisterAI.exe", true)]
    [InlineData(@"C:\Windows\System32\cmd.exe", false)]
    [InlineData(@"C:\Tools\RegisterAI.exe.cmd", false)]
    [InlineData(@"C:\Tools\RegisterAI.cmd", false)]
    [InlineData(@"C:\Tools\NotRegisterAI.exe", false)]
    [InlineData(@"C:\Tools\RegisterAI.exe\", false)]
    [InlineData("RegisterAI.exe", false)]
    [InlineData(@".\RegisterAI.exe", false)]
    [InlineData("", false)]
    public void OnlyAFileNamedRegisterAiByItsFullPathMayBeStarted(string path, bool mayStart)
    {
        Assert.Equal(mayStart, RegisterAiTool.MayStart(path));
    }
}

/// <summary>
/// A copy of Windows PowerShell named RegisterAI.exe, in a temporary folder of its own, for the tests that start a process
/// through <see cref="RegisterAiTool"/>, which starts nothing by any other name. The copy runs as the original does, because
/// PowerShell finds its engine through the registry and not in its own folder. The folder goes when the class's tests are done.
/// </summary>
public sealed class RegisterAiStandIn : IDisposable
{
    /// <summary>The real Windows PowerShell.</summary>
    public static readonly string PowerShell = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");

    public RegisterAiStandIn()
    {
        Folder = Path.Combine(Path.GetTempPath(), "outlookai-registerai-standin-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Folder);
        Executable = Path.Combine(Folder, RegisterAiTool.FileName);
        File.Copy(PowerShell, Executable);
    }

    /// <summary>The folder it is in.</summary>
    public string Folder { get; }

    /// <summary>The stand-in, <c>&lt;temp&gt;\q246-registerai-standin-&lt;id&gt;\RegisterAI.exe</c>.</summary>
    public string Executable { get; }

    public void Dispose()
    {
        // A run a test abandoned may still be ending; give it a moment, and leave the folder if it holds on.
        for (int i = 0; i < 50 && Directory.Exists(Folder); i++)
        {
            try { Directory.Delete(Folder, recursive: true); }
            catch (IOException) { Thread.Sleep(200); }
            catch (UnauthorizedAccessException) { Thread.Sleep(200); }
        }
    }
}
