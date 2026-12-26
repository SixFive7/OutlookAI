using System.Diagnostics;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A pane request's pure parts: the arguments Claude Code is started with, what its events mean, when silence is too
/// long, and the words the person reads. The event lines are the shapes Claude Code 2.1.358 printed on 2026-12-26 against
/// a stand-in for the API on this PC, cut to what is read.
/// </summary>
public sealed class ClaudeRequestTests
{
    private const string Success = """{"type":"result","subtype":"success","is_error":false,"stop_reason":"end_turn","result":"Dear all"}""";

    private static ClaudeAnswer Read(string line, int? exitCode = 0, string stderr = "")
    {
        var stream = new ClaudeStream();
        stream.Read(line);
        return stream.Answer(stderr, exitCode);
    }

    [Theory]
    [InlineData(null, "opus")]
    [InlineData("", "opus")]
    [InlineData("two words", "opus")]
    [InlineData("(claude-code)", null)]
    [InlineData("sonnet", "sonnet")]
    [InlineData(" claude-opus-4-6 ", "claude-opus-4-6")]
    [InlineData("opus[1m]", "opus[1m]")]
    public void TheStoredModel_AbsentIsTheNewestOpus_AndAPersonsChoiceStands(string? stored, string? sent)
    {
        Assert.Equal(sent, ClaudeCommand.ModelToSend(stored));
    }

    [Fact]
    public void TheValueForClaudeCodesOwnChoice_IsNoModelId_SoAnOlderOutlookAIReadsItAsNoValue()
    {
        Assert.False(ModelCatalog.IsWellFormedModelId(ClaudeCommand.ClaudeCodeDecides));
        Assert.Contains(ModelCatalog.BuildChoices(), c => c.Kind == ModelChoiceKind.ClaudeCodeDecides && c.Alias == ClaudeCommand.ClaudeCodeDecides);
    }

    [Theory]
    [InlineData("opus")]
    [InlineData(null)]
    public void EveryRequest_HasNoTools_NoServers_NoTranscript_AndTheHighestEffortTwice(string? model)
    {
        IReadOnlyList<string> arguments = ClaudeCommand.Arguments(model);

        Assert.Equal("", arguments[IndexOf(arguments, "--tools") + 1]);
        Assert.Contains("--strict-mcp-config", arguments);
        Assert.DoesNotContain("--mcp-config", arguments);
        Assert.Contains("--no-session-persistence", arguments);
        Assert.Equal("1", arguments[IndexOf(arguments, "--max-turns") + 1]);
        Assert.Equal("max", arguments[IndexOf(arguments, "--effort") + 1]);
        object? settings = JsonTree.Parse(arguments[IndexOf(arguments, "--settings") + 1]);
        Assert.Equal("max", JsonTree.Text(JsonTree.Member(settings, "env"), "CLAUDE_CODE_EFFORT_LEVEL"));
        Assert.Equal(model != null, arguments.Contains("--model"));
        Assert.Contains("--include-partial-messages", arguments);
    }

    [Fact]
    public void WithoutTheEffortOption_EverythingElseStays()
    {
        Assert.Equal(
            ClaudeCommand.Arguments("opus").Where(a => a != "--effort" && a != "max"),
            ClaudeCommand.Arguments("opus", withEffort: false));
        Assert.Throws<ArgumentException>(() => ClaudeCommand.Arguments("a\" --x \""));
    }

    [Fact]
    public void AnUnknownOption_IsReadFromStderr_AndOnlyTheEffortMayBeLeftOut()
    {
        Assert.Equal("--effort", ClaudeCommand.UnknownOption("error: unknown option '--effort'\r\n"));
        Assert.Null(ClaudeCommand.UnknownOption("something else"));
        Assert.True(ClaudeCommand.MayRunWithout("--effort"));
        Assert.False(ClaudeCommand.MayRunWithout("--tools"));
        Assert.False(ClaudeCommand.MayRunWithout("--strict-mcp-config"));
        Assert.False(ClaudeCommand.MayRunWithout("--no-session-persistence"));
        Assert.False(ClaudeCommand.MayRunWithout(null));
    }

    [Fact]
    public void TheResultDocumentIsTheAnswer_AndTheAssistantsOwnTextNever()
    {
        var stream = new ClaudeStream();
        stream.Read("""{"type":"system","subtype":"init","model":"claude-opus-5-6"}""");
        stream.Read("""{"type":"assistant","message":{"content":[{"type":"text","text":"API Error: 400"}]}}""");
        stream.Read("a hook printed this");
        Assert.False(stream.HasResult);
        Assert.Null(stream.Answer("", 0).Text);

        stream.Read(Success);
        Assert.Equal("Dear all", stream.Answer("", 0).Text);
        Assert.Null(stream.Answer("", 0).Error);
    }

    [Theory]
    [InlineData("""{"type":"result","subtype":"success","is_error":true,"result":"Not logged in · Please run /login"}""", 1, "not authenticated")]
    [InlineData("""{"type":"result","subtype":"success","is_error":true,"result":"API Error: Repeated 529 Overloaded errors."}""", 1, "Overloaded")]
    [InlineData("""{"type":"result","subtype":"error_max_turns","is_error":true,"errors":["Reached maximum number of turns (1)"]}""", 1, "turn limit reached")]
    [InlineData("""{"type":"result","subtype":"error_during_execution","result":"half a mail"}""", 0, "could not complete")]
    [InlineData("""{"type":"result","subtype":"success","is_error":false,"stop_reason":"refusal","result":"half a mail"}""", 0, "declined")]
    [InlineData("""{"type":"result","subtype":"success","is_error":false,"result":""}""", 0, "empty answer")]
    [InlineData("""{"type":"result","subtype":"success","is_error":false,"result":" \n "}""", 0, "empty answer")]
    [InlineData("""{"type":"result","subtype":"success","is_error":false}""", 0, "empty answer")]
    [InlineData("""{"type":"result","subtype":"success","is_error":false,"result":"half a mail"}""", 1, "could not complete")]
    public void AFailedRefusedOrEmptyResult_IsNeverAnAnswer(string line, int exitCode, string says)
    {
        ClaudeAnswer answer = Read(line, exitCode);

        Assert.Null(answer.Text);
        Assert.Contains(says, answer.Error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ARunWithoutAResult_SaysWhatStderrSaid_ThenTheExitCode()
    {
        Assert.Contains("exited with code 7", new ClaudeStream().Answer("", 7).Error, StringComparison.Ordinal);
        Assert.Contains("boom", new ClaudeStream().Answer("boom", 1).Error, StringComparison.Ordinal);
        Assert.Contains("empty response", new ClaudeStream().Answer("", 0).Error, StringComparison.Ordinal);
    }

    [Fact]
    public void TheEventsSayWhatClaudeCodeIsDoing_AndWhichModelAnswered()
    {
        var stream = new ClaudeStream();
        stream.Read("""{"type":"system","subtype":"status","status":"requesting"}""");
        Assert.Equal("waiting for Claude", stream.Detail);
        stream.Read("""{"type":"system","subtype":"api_retry","attempt":2,"max_retries":10,"error_status":529}""");
        Assert.Equal("no answer from Claude yet, trying again, 2 of 10", stream.Detail);
        stream.Read("""{"type":"stream_event","event":{"type":"content_block_start","content_block":{"type":"thinking"}}}""");
        Assert.Equal("thinking", stream.Detail);
        stream.Read("""{"type":"stream_event","event":{"type":"ping"}}""");
        Assert.Equal("thinking", stream.Detail);
        stream.Read("""{"type":"stream_event","event":{"type":"content_block_start","content_block":{"type":"text"}}}""");
        Assert.Equal("writing", stream.Detail);
        Assert.Null(stream.ModelNotice);
        stream.Read("""{"type":"system","subtype":"model_fallback","content":"Switched to Opus 5.5"}""");
        Assert.Equal("Switched to Opus 5.5", stream.ModelNotice);
    }

    [Fact]
    public void SilenceCountsOnlyWhileNothingComes_AndASleepingPcCountsAsOneStep()
    {
        var watch = new SilenceWatch(TimeSpan.FromSeconds(10), TimeSpan.Zero);
        Assert.False(watch.Look(TimeSpan.FromSeconds(4), signOfLife: false));
        Assert.False(watch.Look(TimeSpan.FromSeconds(8), signOfLife: true));
        Assert.Equal(TimeSpan.Zero, watch.Silent);

        // The lid was closed for an hour.
        Assert.False(watch.Look(TimeSpan.FromSeconds(3608), signOfLife: false));
        Assert.Equal(SilenceWatch.LongestStep, watch.Silent);
        Assert.False(watch.Look(TimeSpan.FromSeconds(3612), signOfLife: false));
        Assert.True(watch.Look(TimeSpan.FromSeconds(3613), signOfLife: false));
    }

    [Theory]
    [InlineData(-1, "0 s")]
    [InlineData(45, "45 s")]
    [InlineData(200, "3 min 20 s")]
    [InlineData(3725, "1 h 2 min")]
    public void TheRunningTimeIsInTheWordsAPersonReads(int seconds, string words)
    {
        Assert.Equal(words, ClaudeProgressText.Duration(TimeSpan.FromSeconds(seconds)));
        Assert.Equal("Working... " + words, ClaudeProgressText.Working(TimeSpan.FromSeconds(seconds), null));
        Assert.Equal("Working... " + words + " (thinking)", ClaudeProgressText.Working(TimeSpan.FromSeconds(seconds), "thinking"));
    }

    [Fact]
    public void TheSilenceMessageNamesTheLimit()
    {
        Assert.StartsWith("Claude Code gave no sign of life for 15 minutes", ClaudeProgressText.NoSignOfLife(TimeSpan.FromMinutes(15)), StringComparison.Ordinal);
        Assert.StartsWith("Claude Code gave no sign of life for 90 seconds", ClaudeProgressText.NoSignOfLife(TimeSpan.FromSeconds(90)), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEmptyDraftIsReplacedAtOnce_AndAnyOtherOnlyOnASecondPressWithinFiveSeconds()
    {
        var asking = new DraftReplacement();
        Assert.True(asking.Press(TimeSpan.Zero, new DraftContent(" \r\n\t", 0, 0)));

        var draft = new DraftContent("Dear all", 0, 0);
        Assert.False(asking.Press(TimeSpan.FromSeconds(1), draft));
        Assert.True(asking.IsAsking);
        Assert.True(asking.Press(TimeSpan.FromSeconds(6), draft));
        Assert.False(asking.IsAsking);

        Assert.False(asking.Press(TimeSpan.FromSeconds(10), draft));
        Assert.False(asking.Press(TimeSpan.FromSeconds(15.1), draft));
        Assert.False(asking.Press(TimeSpan.FromSeconds(16), new DraftContent("Dear all,", 0, 0)));
        asking.Reset();
        Assert.False(asking.Press(TimeSpan.FromSeconds(17), new DraftContent("Dear all,", 0, 0)));
    }

    [Theory]
    [InlineData("", 1, 0)]
    [InlineData("", 0, 1)]
    [InlineData("x", 0, 0)]
    public void APictureATableOrText_IsSomethingToLose(string text, int objects, int tables)
    {
        Assert.True(new DraftContent(text, objects, tables).HasSomethingToLose);
    }

    [Fact]
    public void TheWorkFolderIsAnEmptyOneOfItsOwn_AndOneWithContentIsLeftAlone()
    {
        string root = Path.Combine(Path.GetTempPath(), "p-work-" + Guid.NewGuid().ToString("N"));
        try
        {
            string first = ClaudeWorkFolder.Prepare(root);
            Assert.Equal(first, ClaudeWorkFolder.Prepare(root));
            Assert.Empty(Directory.EnumerateFileSystemEntries(first));

            string left = Path.Combine(first, ".mcp.json");
            File.WriteAllText(left, "{}");
            string second = ClaudeWorkFolder.Prepare(root);
            Assert.NotEqual(first, second);
            Assert.Empty(Directory.EnumerateFileSystemEntries(second));
            Assert.True(File.Exists(left));
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }

    private static int IndexOf(IReadOnlyList<string> arguments, string option)
    {
        int at = arguments.ToList().IndexOf(option);
        Assert.True(at >= 0 && at + 1 < arguments.Count, option + " must be there, with a value");
        return at;
    }
}

/// <summary>
/// <see cref="ClaudeProcess"/> against a stub that plays Claude Code: a small program named claude.exe, compiled here by
/// the .NET Framework's own compiler, that does what the prompt's first word says.
/// </summary>
public sealed class ClaudeProcessTests : IClassFixture<ClaudeStub>
{
    private static readonly TimeSpan Long = TimeSpan.FromSeconds(60);

    private readonly ClaudeStub _stub;

    public ClaudeProcessTests(ClaudeStub stub)
    {
        _stub = stub;
    }

    private ClaudeRun Ask(string prompt, TimeSpan silence, CancellationToken stop = default, Action<string?>? progress = null) =>
        new ClaudeProcess(_stub.Executable, _stub.Folder).Ask("opus", prompt, silence, stop, progress);

    [Fact]
    public void ARequestLongerThanTheLimitOnSilence_GoesOnWhileEventsCome()
    {
        var details = new List<string?>();
        Stopwatch clock = Stopwatch.StartNew();
        ClaudeRun run = Ask("slow", TimeSpan.FromSeconds(3), progress: d => { lock (details) { details.Add(d); } });

        Assert.Equal("the answer", run.Answer.Text);
        Assert.True(clock.Elapsed > TimeSpan.FromSeconds(6), "the stub must run longer than the limit: " + clock.Elapsed);
        Assert.Contains("thinking", details);
    }

    [Fact]
    public void ASilentRequestIsEnded_WithTheProcessItStarted()
    {
        ClaudeRun run = Ask("silent", TimeSpan.FromSeconds(2));

        Assert.Null(run.Answer.Text);
        Assert.False(run.Stopped);
        Assert.StartsWith("Claude Code gave no sign of life for 2 seconds", run.Answer.Error, StringComparison.Ordinal);
        AssertGone(run);
    }

    [Fact]
    public void AStoppedRequestIsEnded_WithTheProcessItStarted()
    {
        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(2));
        Stopwatch clock = Stopwatch.StartNew();
        ClaudeRun run = Ask("silent", Long, stop.Token);

        Assert.True(run.Stopped);
        Assert.Equal(ClaudeProgressText.Stopped, run.Answer.Error);
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(20), "Stop took " + clock.Elapsed);
        AssertGone(run);
    }

    [Fact]
    public void AFailedRequestGivesClaudeCodesOwnWords_ThoughItExitsWithACode()
    {
        ClaudeRun run = Ask("fail", Long);

        Assert.Null(run.Answer.Text);
        Assert.Contains("Overloaded", run.Answer.Error, StringComparison.Ordinal);
    }

    [Fact]
    public void AClaudeCodeWithoutTheEffortOption_IsAskedAgainWithoutIt_AndOneWithoutToolsOptionIsRefused()
    {
        Assert.Equal("the answer", Ask("no---effort", Long).Answer.Text);

        ClaudeRun old = Ask("no---tools", Long);
        Assert.Null(old.Answer.Text);
        Assert.Contains("too old", old.Answer.Error, StringComparison.Ordinal);
        Assert.Contains("--tools", old.Answer.Error, StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyAFileNamedClaudeExe_ByItsFullPath_IsEverStarted()
    {
        Assert.True(ClaudeProcess.MayStart(@"C:\Users\<user>\.local\bin\claude.exe"));
        Assert.False(ClaudeProcess.MayStart("claude.exe"));
        Assert.False(ClaudeProcess.MayStart(@"C:\Windows\System32\cmd.exe"));
        Assert.Contains("was not found", new ClaudeProcess(@"C:\nowhere\claude.exe", _stub.Folder)
            .Ask(null, "x", Long, CancellationToken.None, null).Answer.Error, StringComparison.Ordinal);
    }

    /// <summary>The stub says on stderr which processes it is: itself and the one it started.</summary>
    private static void AssertGone(ClaudeRun run)
    {
        string[] ids = run.Error.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(2, ids.Length);
        foreach (string id in ids)
        {
            bool running;
            try
            {
                using Process process = Process.GetProcessById(int.Parse(id, System.Globalization.CultureInfo.InvariantCulture));
                running = !process.WaitForExit(5000);
            }
            catch (ArgumentException)
            {
                running = false;
            }

            Assert.False(running, "process " + id + " is still running");
        }
    }
}

/// <summary>The stub program, made once for the class.</summary>
public sealed class ClaudeStub : IDisposable
{
    private const string Source = """
        using System;
        using System.Diagnostics;
        using System.IO;
        using System.Text;
        using System.Threading;

        internal static class Program
        {
            private static int Main(string[] args)
            {
                if (args.Length == 1 && args[0] == "sleep") { Thread.Sleep(60000); return 0; }
                string prompt = new StreamReader(Console.OpenStandardInput(), Encoding.UTF8).ReadToEnd();
                if (prompt.StartsWith("no-"))
                {
                    string option = prompt.Substring(3);
                    if (Array.IndexOf(args, option) >= 0) { Console.Error.WriteLine("error: unknown option '" + option + "'"); return 1; }
                }
                Console.WriteLine("{\"type\":\"system\",\"subtype\":\"status\"}");
                if (prompt == "silent")
                {
                    ProcessStartInfo start = new ProcessStartInfo(Process.GetCurrentProcess().MainModule.FileName, "sleep");
                    start.UseShellExecute = false;
                    start.CreateNoWindow = true;
                    Console.Error.WriteLine(Process.GetCurrentProcess().Id + " " + Process.Start(start).Id);
                    Thread.Sleep(60000);
                }
                if (prompt == "slow")
                {
                    for (int i = 0; i < 16; i++) { Thread.Sleep(500); Console.WriteLine("{\"type\":\"system\",\"subtype\":\"thinking_tokens\"}"); }
                }
                if (prompt == "fail")
                {
                    Console.WriteLine("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"result\":\"API Error: Repeated 529 Overloaded errors.\"}");
                    return 1;
                }
                Console.WriteLine("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":false,\"result\":\"the answer\"}");
                return 0;
            }
        }
        """;

    public ClaudeStub()
    {
        Folder = Path.Combine(Path.GetTempPath(), "p-claude-stub-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Folder);
        string source = Path.Combine(Folder, "stub.cs");
        File.WriteAllText(source, Source, new UTF8Encoding(false));
        T2.ClaudeCliStandIn.Compile(source, Executable);
    }

    public string Folder { get; }

    public string Executable => Path.Combine(Folder, "claude.exe");

    public void Dispose()
    {
        for (int attempt = 0; attempt < 20; attempt++)
        {
            try
            {
                Directory.Delete(Folder, recursive: true);
                return;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Thread.Sleep(250);
            }
        }
    }
}
