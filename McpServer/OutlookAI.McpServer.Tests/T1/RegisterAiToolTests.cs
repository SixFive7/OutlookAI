using System.Diagnostics;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The process half of <see cref="RegisterAiTool"/> (Q246), with Windows PowerShell standing in for
/// RegisterAI - the build VM has no RegisterAI, and these tests are about the pipes, the wait and the
/// exit code, not about any app. The stand-in's script goes in as <c>-EncodedCommand</c>, so no quoting
/// stands between the test and what runs.
/// <para>
/// The one rule they hold above all: <b>RegisterAI is never ended here.</b> Ended while it starts a
/// client, it leaves that client suspended for good (BrowserAI measured 10 of 10 on 2026-11-18), so a
/// run whose wait runs out is abandoned and goes on to its own end.
/// </para>
/// </summary>
public sealed class RegisterAiToolTests
{
    private static readonly string PowerShell = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");

    private static string[] Script(string script)
    {
        return new[] { "-NoProfile", "-NonInteractive", "-EncodedCommand", Convert.ToBase64String(Encoding.Unicode.GetBytes(script)) };
    }

    [Fact]
    public void TheDocumentArrivesAsUtf8_WithTheExitCodeAndTheRunsOwnVariables()
    {
        var tool = new RegisterAiTool(PowerShell, new Dictionary<string, string> { ["Q246_MARKER"] = "scratch-home" });
        const string script = "[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); "
            + "[Console]::Out.Write('{\"tool\":\"registerai\",\"schema\":1,\"exitCode\":3,\"home\":\"' + $env:Q246_MARKER + '\",\"word\":\"caf' + [char]0xE9 + '\"}'); "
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
        string marker = Path.Combine(Path.GetTempPath(), "q246-abandoned-" + Guid.NewGuid().ToString("N") + ".txt");
        try
        {
            var tool = new RegisterAiTool(PowerShell);
            string script = "Start-Sleep -Milliseconds 2500; Set-Content -LiteralPath '" + marker + "' -Value 'ran to its end'";

            var clock = Stopwatch.StartNew();
            RegisterAiRun run = tool.Run(Script(script), TimeSpan.FromMilliseconds(300));
            TimeSpan returnedAfter = clock.Elapsed;

            Assert.True(run.TimedOut);
            Assert.Null(run.ExitCode);
            Assert.Null(run.Failure);
            Assert.True(returnedAfter < TimeSpan.FromSeconds(2), "Run waited " + returnedAfter + " for a wait of 300 ms");
            Assert.False(RegisterAiDocument.TryRead(run, out _, out string problem));
            Assert.Contains("left to finish on its own", problem, StringComparison.Ordinal);

            // Ended, it would never write the marker; abandoned, it does.
            var deadline = Stopwatch.StartNew();
            while (!File.Exists(marker) && deadline.Elapsed < TimeSpan.FromSeconds(30))
                Thread.Sleep(100);
            Assert.True(File.Exists(marker), "the abandoned run did not get to its end: it was ended");
        }
        finally
        {
            for (int i = 0; i < 20 && File.Exists(marker); i++)
            {
                try { File.Delete(marker); }
                catch (IOException) { Thread.Sleep(100); }
            }
        }
    }

    /// <summary>
    /// A client RegisterAI starts inherits RegisterAI's own pipes, so one that outlives it holds them open
    /// and a read to the end would not end (BrowserAI's gate at a557aa0f). The whole document is taken as
    /// soon as it reads as one, well inside the drain bound.
    /// </summary>
    [Fact]
    public void AChildThatHoldsThePipesOpenDoesNotHoldTheAnswer()
    {
        var tool = new RegisterAiTool(PowerShell);
        const string script = "$p = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList '-NoProfile','-Command','Start-Sleep -Seconds 15' -NoNewWindow -PassThru; "
            + "[Console]::Out.Write('{\"tool\":\"registerai\",\"schema\":1,\"exitCode\":0,\"child\":' + $p.Id + '}'); [Console]::Out.Flush(); exit 0";

        var clock = Stopwatch.StartNew();
        RegisterAiRun run = tool.Run(Script(script), TimeSpan.FromSeconds(60));
        TimeSpan took = clock.Elapsed;

        int? child = JsonTree.Integer(JsonTree.Parse(run.Output), "child");
        Process? holder = null;
        try
        {
            Assert.Equal(0, run.ExitCode);
            Assert.NotNull(child);
            try { holder = Process.GetProcessById(child!.Value); }
            catch (ArgumentException) { }
            Assert.True(took < TimeSpan.FromSeconds(4.5), "Run took " + took + " - it waited for a pipe a child still held");
        }
        finally
        {
            // The stand-in's own child, ended by the test that started it; RegisterAI's would be left alone.
            try { holder?.Kill(); }
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception) { }
            holder?.Dispose();
        }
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
}
