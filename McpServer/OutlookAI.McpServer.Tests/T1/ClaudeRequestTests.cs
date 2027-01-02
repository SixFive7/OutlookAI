// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Diagnostics;
using System.Reflection;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A request from the add-in's pane, without a process: the arguments Claude Code is started with, what its events mean, when
/// a silence is too long, and the words the person reads. The events are lines that Claude Code 2.1.358 printed, cut to what
/// is read.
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

    [Fact]
    public void NoTwoEntriesOfTheModelList_AskForTheSame()
    {
        // The last entry asks for what a person types.
        IEnumerable<string?> asked = ModelCatalog.BuildChoices().SkipLast(1).Select(c => ClaudeCommand.ModelToSend(c.Alias));

        Assert.Equal(new[] { "opus", null, "fable", "sonnet", "haiku" }, asked);
        Assert.True(ModelCatalog.IsKnownFamily("opus[1m]"));
        Assert.False(ModelCatalog.IsKnownFamily("opsu"));
    }

    /// <summary>
    /// The last five are not in the list, and an earlier OutlookAI can have stored them. What somebody chose goes on being
    /// asked for as it is.
    /// </summary>
    [Theory]
    [InlineData(null, "Newest Opus")]
    [InlineData("(claude-code)", "Let Claude Code decide")]
    [InlineData("fable", "Fable")]
    [InlineData("Haiku", "Haiku")]
    [InlineData("claude-opus-4-6", "Custom")]
    [InlineData("best", "Newest Opus")]
    [InlineData("opus", "Newest Opus")]
    [InlineData("opus[1m]", "Newest Opus")]
    [InlineData("sonnet[1m]", "Sonnet")]
    [InlineData("opusplan", "Sonnet")]
    public void AStoredModel_ShowsAsTheEntryThatGivesIt_AndIsAskedForAsItWasStored(string? stored, string entry)
    {
        Assert.StartsWith(entry, ModelCatalog.BuildChoices()[ModelCatalog.EntryFor(stored)].Label, StringComparison.Ordinal);
        Assert.Equal(stored switch { null => "opus", "(claude-code)" => null, _ => stored }, ClaudeCommand.ModelToSend(stored));
    }

    /// <summary>
    /// The whole command line: no tools, no servers, no transcript, no file that the text names, the highest effort twice,
    /// and the events. Claude Code 2.1.358 takes every option of it. <see cref="ClaudeQuestionTests"/> and the live pane
    /// tests read it back from the program that was started with it.
    /// </summary>
    internal static readonly string[] TheLine =
    {
        "-p", "--input-format", "stream-json", "--output-format", "stream-json", "--verbose", "--include-partial-messages",
        "--tools", "", "--strict-mcp-config", "--no-session-persistence",
        "--settings", """{"env":{"CLAUDE_CODE_EFFORT_LEVEL":"max","CLAUDE_CODE_DISABLE_ATTACHMENTS":"1","DISABLE_COMPACT":"1"},"permissions":{"deny":["Read(//**)","Read(~/**)","Read(/**)","Read(**)"]}}""",
        "--max-turns", "1", "--effort", "max",
    };

    [Fact]
    public void TheArgumentsAreExactlyThese_AndTheModelIsAskedForOnlyWhenThereIsOne()
    {
        Assert.Equal(TheLine.Concat(new[] { "--model", "opus" }), ClaudeCommand.Arguments("opus"));
        Assert.Equal(TheLine, ClaudeCommand.Arguments(null));
        Assert.Throws<ArgumentException>(() => ClaudeCommand.Arguments("a\" --x \""));
    }

    [Fact]
    public void AnOptionClaudeCodeDoesNotKnow_IsLeftOutOnlyWhenTheRequestIsAsSafeWithoutIt()
    {
        Assert.Equal("--effort", ClaudeCommand.UnknownOption("error: unknown option '--effort'\r\n"));
        Assert.Null(ClaudeCommand.UnknownOption("something else"));
        Assert.Equal(TheLine.SkipLast(2), ClaudeCommand.Arguments(null, new[] { "--effort" }));
        Assert.Equal(TheLine.SkipLast(4), ClaudeCommand.Arguments(null, new[] { "--effort", "--max-turns" }));

        Assert.Equal(
            new[] { "--max-turns", "--effort" },
            TheLine.Where(a => a.StartsWith('-') && ClaudeCommand.MayRunWithout(a)));
        Assert.False(ClaudeCommand.MayRunWithout("--input-format"));
        Assert.False(ClaudeCommand.MayRunWithout("--model"));
        Assert.False(ClaudeCommand.MayRunWithout(null));
    }

    /// <summary>
    /// What can be tried after a request without an answer. The lines are what Claude Code 2.1.358 printed for each of these
    /// answers of the API, cut to what is read.
    /// </summary>
    [Theory]
    [InlineData(Success, ClaudeTrouble.None)]
    [InlineData("""{"type":"result","is_error":true,"api_error":"prompt_too_long","terminal_reason":"blocking_limit","result":"Prompt is too long"}""", ClaudeTrouble.TooMuch)]
    [InlineData("""{"type":"result","is_error":true,"api_error":"request_too_large","api_error_status":413,"result":"Request too large"}""", ClaudeTrouble.TooMuch)]
    [InlineData("""{"type":"result","is_error":true,"api_error":"pdf_too_large","api_error_status":400,"result":"PDF too large"}""", ClaudeTrouble.TooMuch)]
    [InlineData("""{"type":"result","is_error":true,"api_error_status":413,"result":"x"}""", ClaudeTrouble.TooMuch)]
    [InlineData("""{"type":"result","is_error":true,"api_error":"pdf_password_protected","api_error_status":400,"result":"x"}""", ClaudeTrouble.Refused)]
    [InlineData("""{"type":"result","is_error":true,"api_error_status":400,"result":"API Error: 400 something else"}""", ClaudeTrouble.Refused)]
    [InlineData("""{"type":"result","is_error":true,"api_error_status":401,"result":"Please run /login"}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":true,"api_error_status":429,"result":"x"}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":true,"api_error_status":529,"result":"x"}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":true,"result":"Not logged in"}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":false,"stop_reason":"refusal","result":"x"}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":false,"result":""}""", ClaudeTrouble.Other)]
    [InlineData("""{"type":"result","is_error":true,"result":"something new"}""", ClaudeTrouble.Conversation)]
    [InlineData("""{"type":"system","subtype":"status"}""", ClaudeTrouble.Conversation)]
    public void ARequestWithoutAnAnswer_SaysWhatKindOfTroubleItWas(string line, ClaudeTrouble trouble)
    {
        var stream = new ClaudeStream();
        stream.Read(line);
        Assert.Equal(trouble, stream.Trouble(null));
    }

    [Fact]
    public void ARequestTriedAgainInVain_IsTroubleOfTheService_AndAConversationThatWasShortenedCannotGoOn()
    {
        const string failed = """{"type":"result","is_error":true,"result":"something new"}""";
        const string again = """{"type":"system","subtype":"api_retry","attempt":10,"max_retries":10}""";
        var service = new ClaudeStream();
        service.Read(again);
        service.Read(failed);
        Assert.Equal(ClaudeTrouble.Other, service.Trouble(null));

        var later = new ClaudeStream();
        later.Read(again);
        later.Read("""{"type":"stream_event","event":{"type":"message_start"}}""");
        later.Read(failed);
        Assert.Equal(ClaudeTrouble.Conversation, later.Trouble(null));

        var shortened = new ClaudeStream();
        shortened.Read("""{"type":"system","subtype":"compact_boundary"}""");
        shortened.Read(Success);
        Assert.Equal("Dear all", shortened.Answer("", null).Text);
        Assert.Equal(ClaudeTrouble.Conversation, shortened.Trouble(null));
    }

    /// <summary>
    /// The only sign that Claude Code left a file out of a request is an event that looks like one of the assistant's.
    /// </summary>
    [Fact]
    public void AFileThatAnthropicRefused_IsNoticed_ThoughTheResultIsASuccess()
    {
        var stream = new ClaudeStream();
        stream.Read("""{"type":"assistant","message":{"content":[]}}""");
        Assert.Null(stream.RemovedMedia);
        stream.Read("""{"type":"assistant","is_api_error_message":true,"error":"invalid_request","api_error":"media_removed","api_error_params":{"media":"image","media_reason":"unprocessable"}}""");
        stream.Read(Success);
        Assert.Equal("image", stream.RemovedMedia);
        Assert.Equal(ClaudeTrouble.None, stream.Trouble(null));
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
    [InlineData("""{"type":"result","subtype":"success","is_error":true,"result":"Not logged in · Please run /login"}""", 1, "not signed in")]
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

    private const string TextDelta = """{"type":"text_delta","text":"half a mail"}""";
    private const string ThinkingDelta = """{"type":"thinking_delta","thinking":"hm"}""";

    /// <summary>The events of one message from Claude: what it holds, and why the API ended it.</summary>
    private static void ReadMessage(ClaudeStream stream, string delta, string stopReason, string startedBy = "null")
    {
        foreach (string item in new[]
        {
            """{"type":"message_start"}""",
            $$$"""{"type":"content_block_delta","delta":{{{delta}}}}""",
            $$$"""{"type":"message_delta","delta":{"stop_reason":"{{{stopReason}}}"}}""",
        })
        {
            stream.Read($$$"""{"type":"stream_event","event":{{{item}}},"parent_tool_use_id":{{{startedBy}}}}""");
        }
    }

    [Fact]
    public void AnAnswerCutOffAtTheOutputLimit_IsNotItsLastPiece()
    {
        var stream = new ClaudeStream();
        ReadMessage(stream, TextDelta, "max_tokens");
        ReadMessage(stream, TextDelta, "end_turn");
        stream.Read(Success);

        Assert.Null(stream.Answer("", 0).Text);
        Assert.Contains("too long", stream.Answer("", 0).Error, StringComparison.Ordinal);
    }

    [Fact]
    public void ThinkingOrASubagentThatReachesTheOutputLimit_TakesNothingFromTheAnswer()
    {
        var stream = new ClaudeStream();
        ReadMessage(stream, TextDelta, "end_turn");
        ReadMessage(stream, ThinkingDelta, "max_tokens");
        ReadMessage(stream, TextDelta, "max_tokens", startedBy: "\"toolu_1\"");
        ReadMessage(stream, TextDelta, "end_turn");
        stream.Read(Success);

        Assert.Equal("Dear all", stream.Answer("", 0).Text);
    }

    [Fact]
    public void ARunWithoutAResult_SaysWhatStderrSaid_ThenTheExitCode()
    {
        Assert.Contains("exited with code 7", new ClaudeStream().Answer("", 7).Error, StringComparison.Ordinal);
        Assert.Contains("boom", new ClaudeStream().Answer("boom", 1).Error, StringComparison.Ordinal);
        Assert.Contains("empty response", new ClaudeStream().Answer("", 0).Error, StringComparison.Ordinal);

        // Claude Code did start, or it could not have said this. What is missing is another program, here one of a hook.
        Assert.Equal(
            "Claude Code error: 'mytool' is not recognized as an internal or external command",
            new ClaudeStream().Answer("'mytool' is not recognized as an internal or external command\r\n", 1).Error);
    }

    [Fact]
    public void ALineThatCannotBeRead_IsKeptAsItCame_AndNoMoreOfThemThanFitsAMessage()
    {
        var stream = new ClaudeStream();
        for (int i = 0; i < 100; i++)
        {
            stream.Read("""{"n":1e999}""");
        }

        string error = stream.Answer("", 0).Error!;
        Assert.Contains("1e999", error, StringComparison.Ordinal);
        Assert.InRange(error.Length, 500, 600);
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

        // The laptop slept for an hour.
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
        Assert.Equal(
            "Incorporating changes since the last AI call... " + words + " (thinking)",
            ClaudeProgressText.Working(TimeSpan.FromSeconds(seconds), "thinking", incorporating: true));
    }

    [Fact]
    public void TheSilenceMessageNamesTheLimit()
    {
        Assert.StartsWith("Claude Code gave no sign of life for 15 minutes", ClaudeProgressText.NoSignOfLife(TimeSpan.FromMinutes(15)), StringComparison.Ordinal);
        Assert.StartsWith("Claude Code gave no sign of life for 90 seconds", ClaudeProgressText.NoSignOfLife(TimeSpan.FromSeconds(90)), StringComparison.Ordinal);
    }

    /// <summary>The double-click time Windows comes with.</summary>
    private static readonly TimeSpan DoubleClick = TimeSpan.FromMilliseconds(500);

    [Fact]
    public void AnEmptyDraftIsReplacedAtOnce_AndAnyOtherOnlyOnASecondPressWithinFiveSeconds()
    {
        var asking = new DraftReplacement(DoubleClick);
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

    [Fact]
    public void ADoubleClickIsOnePress_AndThePressAfterItAnswers()
    {
        var asking = new DraftReplacement(DoubleClick);
        var draft = new DraftContent("Dear all", 0, 0);
        Assert.False(asking.Press(TimeSpan.FromSeconds(1), draft));
        Assert.False(asking.Press(TimeSpan.FromSeconds(1.2), draft));
        Assert.False(asking.Press(TimeSpan.FromSeconds(1.5), draft));
        Assert.True(asking.IsAsking);
        Assert.True(asking.Press(TimeSpan.FromSeconds(1.6), draft));
    }

    [Fact]
    public void TheQuestionAboutASignature_StandsAsLongAsItIsShown()
    {
        var asking = new DraftReplacement(DoubleClick, stands: TimeSpan.MaxValue);
        var typedInIt = new DraftContent("See you then.\rKind regards", 0, 0);
        Assert.False(asking.Press(TimeSpan.FromSeconds(1), typedInIt));
        Assert.False(asking.Press(TimeSpan.FromSeconds(1.4), typedInIt));
        Assert.True(asking.Press(TimeSpan.FromHours(1), typedInIt));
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

            // A hook of the person's own that writes a file where Claude Code runs does so in every conversation.
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { first };
            for (int conversation = 0; conversation < 20; conversation++)
            {
                string folder = ClaudeWorkFolder.Prepare(root);
                Assert.True(used.Add(folder), folder + " was used before");
                Assert.Equal(root, Path.GetDirectoryName(folder));
                Assert.Empty(Directory.EnumerateFileSystemEntries(folder));
                File.WriteAllText(Path.Combine(folder, "hook.log"), "x");
            }
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void WhereNoFolderCanBeMade_TheMessageSaysWhy()
    {
        string file = Path.GetTempFileName();
        try
        {
            IOException why = Assert.Throws<IOException>(() => ClaudeWorkFolder.Prepare(file));

            Assert.StartsWith(
                "OutlookAI could not make a folder to run Claude Code in, under " + file + ". Check that you can write there, and try again. Windows says: ",
                why.Message, StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(file);
        }
    }
}

/// <summary>
/// A single question (<see cref="ClaudeConversation.AskOnce"/>) to a stub that plays Claude Code: a small program named
/// claude.exe, compiled here with the compiler of the .NET Framework, that does what the first word of the question says.
/// </summary>
public sealed class ClaudeQuestionTests : IClassFixture<ClaudeStub>
{
    private static readonly TimeSpan Long = TimeSpan.FromSeconds(60);

    private readonly ClaudeStub _stub;

    public ClaudeQuestionTests(ClaudeStub stub)
    {
        _stub = stub;
    }

    /// <summary>A prompt that a shell, a wrong encoding or a wrong quote would change, and a path as a mail can hold one.</summary>
    private const string AwkwardPrompt = "Rewrite \"this\" & %PATH% | caf\u00e9 \u20ac \ud83d\ude42\r\nThe second line, with a \\\r\n @C:/file.txt";

    /// <summary>
    /// What the started program was given, as that program wrote it down: every argument, with the empty one after
    /// <c>--tools</c>, the folder it runs in, and the words on stdin, to the letter.
    /// </summary>
    [Theory]
    [InlineData("opus")]
    [InlineData(null)]
    public void WhatClaudeCodeIsGiven_IsTheLineTheFolderAndThePromptOnStdin(string? model)
    {
        string folder = _stub.EmptyFolder();
        ClaudeRun run = ClaudeConversation.AskOnce(_stub.Executable, folder, model, AwkwardPrompt, Long, CancellationToken.None, null);

        Assert.Equal("the answer", run.Answer.Text);
        AssertGiven(_stub.Given(), model, folder);
    }

    /// <summary>
    /// The same from the .NET Framework, on which the add-in runs and which has its own code to start and feed a process.
    /// Where the code page is UTF-8, as with Windows' "Beta: Use Unicode UTF-8", it writes a byte order mark before the first
    /// line unless it is kept from it. 1252 is the code page of most PCs in Western Europe.
    /// </summary>
    [Theory]
    [InlineData(1252)]
    [InlineData(65001)]
    public void OnTheNetFramework_ClaudeCodeIsGivenTheSame(int codePage)
    {
        string folder = _stub.EmptyFolder();
        using Process host = StartFrameworkHost(folder, AwkwardPrompt, codePage);
        string said = host.StandardOutput.ReadToEnd() + host.StandardError.ReadToEnd();
        Assert.True(host.WaitForExit(60000), "the .NET Framework host did not end");

        Assert.Equal("the answer", said.Trim());
        AssertGiven(_stub.Given(), "opus", folder);
    }

    /// <summary>
    /// When Outlook ends, crashes or is killed while Claude works, Windows ends Claude Code and everything it started. The
    /// host here is a .NET Framework process that is killed in the middle of a request.
    /// </summary>
    [Fact]
    public void WhenTheHostIsKilled_ClaudeCodeAndTheProcessItStartedAreGone()
    {
        _stub.ForgetProcesses();
        using Process host = StartFrameworkHost(_stub.EmptyFolder(), "silent");
        string? ids = _stub.WaitForProcesses(TimeSpan.FromSeconds(60));
        host.Kill();
        Assert.True(host.WaitForExit(30000), "the host is still running");

        Assert.False(ids == null, "the stub never said it started");
        AssertGone(ids!);
    }

    private static void AssertGiven(ClaudeStub.Call given, string? model, string folder)
    {
        Assert.Equal(model == null ? ClaudeRequestTests.TheLine : ClaudeRequestTests.TheLine.Concat(new[] { "--model", model }), given.Arguments);
        Assert.Equal(Path.GetFullPath(folder), given.Folder, ignoreCase: true);
        Assert.Equal((byte)'{', given.StandardInput[0]);
        using System.Text.Json.JsonDocument message = System.Text.Json.JsonDocument.Parse(given.StandardInput);
        System.Text.Json.JsonElement content = message.RootElement.GetProperty("message").GetProperty("content");
        Assert.Equal(1, content.GetArrayLength());
        Assert.Equal(AwkwardPrompt, content[0].GetProperty("text").GetString());
    }

    /// <summary>
    /// Windows PowerShell, which runs on the .NET Framework, makes one request with the build of OutlookAI.Core that the
    /// add-in carries, and prints the answer. Its input has the code page <paramref name="codePage"/>, and like Outlook it
    /// has no console.
    /// </summary>
    private Process StartFrameworkHost(string folder, string prompt, int codePage = 1252)
    {
        string core = Path.Combine(
            typeof(ClaudeQuestionTests).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().Single(a => a.Key == "AuditLogStressBinDir").Value!,
            "net48", "OutlookAI.Core.AddIn.dll");
        Assert.True(File.Exists(core), core + " is not there");
        string promptFile = Path.Combine(_stub.Folder, "host-prompt.txt");
        File.WriteAllText(promptFile, prompt, new UTF8Encoding(false));
        string script = Path.Combine(_stub.Folder, "host.ps1");
        File.WriteAllText(script, """
            param($Core, $Claude, $Folder, $PromptFile, $CodePage)
            $ErrorActionPreference = 'Stop'
            [void][Reflection.Assembly]::LoadFrom($Core)
            [Console]::InputEncoding = [Text.Encoding]::GetEncoding([int]$CodePage)
            [void](Add-Type -Namespace Win -Name Console -PassThru -MemberDefinition '[DllImport("kernel32.dll")] public static extern bool FreeConsole();')::FreeConsole()
            $prompt = [IO.File]::ReadAllText($PromptFile)
            $run = [OutlookAI.Core.AddIn.ClaudeConversation]::AskOnce($Claude, $Folder, 'opus', $prompt, [TimeSpan]::FromMinutes(5), [Threading.CancellationToken]::None, $null)
            if ($run.Answer.Text) { $run.Answer.Text } else { $run.Answer.Error }
            """, new UTF8Encoding(false));

        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script, "-Core", core, "-Claude", _stub.Executable, "-Folder", folder, "-PromptFile", promptFile, "-CodePage", codePage.ToString(System.Globalization.CultureInfo.InvariantCulture) })
        {
            start.ArgumentList.Add(argument);
        }

        return Process.Start(start)!;
    }

    private ClaudeRun Ask(string prompt, TimeSpan silence, CancellationToken stop = default, Action<string?>? progress = null) =>
        ClaudeConversation.AskOnce(_stub.Executable, _stub.Folder, "opus", prompt, silence, stop, progress);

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
        AssertGone(run.Error);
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
        AssertGone(run.Error);
    }

    /// <summary>
    /// A process that Claude Code starts inherits its output, so that output does not end while the process runs. The answer
    /// does not wait for it, and the process is left alone: it is the person's own.
    /// </summary>
    [Fact]
    public void AnAnswerIsGivenAtOnce_ThoughAProcessClaudeCodeStartedHoldsItsOutput()
    {
        _stub.ForgetProcesses();
        Stopwatch clock = Stopwatch.StartNew();
        ClaudeRun run = Ask("leaves a process", Long);
        TimeSpan took = clock.Elapsed;

        string ids = _stub.WaitForProcesses(TimeSpan.FromSeconds(5))!;
        using Process left = Process.GetProcessById(int.Parse(ids.Split(' ')[1], System.Globalization.CultureInfo.InvariantCulture));
        left.Kill();
        Assert.Equal("the answer", run.Answer.Text);
        Assert.True(took < TimeSpan.FromSeconds(8), "the answer took " + took);
    }

    [Fact]
    public void StopIsHeard_WhileAProcessClaudeCodeStartedHoldsItsOutput()
    {
        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(3));
        Stopwatch clock = Stopwatch.StartNew();
        ClaudeRun run = Ask("leaves a process and no answer", Long, stop.Token);

        Assert.True(run.Stopped);
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(8), "Stop took " + clock.Elapsed);
        AssertGone(run.Error);
    }

    [Fact]
    public void ClaudeCodeIsEnded_AlsoWhereTaskkillCannotStart()
    {
        using Process claude = Process.Start(new ProcessStartInfo(_stub.Executable, "sleep") { UseShellExecute = false, CreateNoWindow = true })!;
        ClaudeRunning.End(claude, () => throw new Win32Exception(2));

        Assert.True(claude.WaitForExit(5000), "it is still running");
    }

    [Fact]
    public void WhatClaudeCodePrints_AndAProgressThatThrows_EndNothing_AndOnlyTheStartOfStderrIsKept()
    {
        ClaudeRun run = Ask("noise", Long, progress: _ => throw new InvalidOperationException("the pane is gone"));

        Assert.Equal("the answer", run.Answer.Text);
        Assert.StartsWith("first words", run.Error, StringComparison.Ordinal);
        Assert.InRange(run.Error.Length, ClaudeRunning.ErrorKept, ClaudeRunning.ErrorKept + 1);
    }

    /// <summary>On the .NET Framework a number too large for a double throws, and uncaught that would end Outlook.</summary>
    [Fact]
    public void OnTheNetFramework_ALineThatCannotBeRead_DoesNotEndTheHost()
    {
        using Process host = StartFrameworkHost(_stub.EmptyFolder(), "noise");
        string said = host.StandardOutput.ReadToEnd() + host.StandardError.ReadToEnd();
        Assert.True(host.WaitForExit(60000), "the .NET Framework host did not end");

        Assert.Equal("the answer", said.Trim());
    }

    [Fact]
    public void AFailedRequestGivesClaudeCodesOwnWords_ThoughItExitsWithACode()
    {
        ClaudeRun run = Ask("fail", Long);

        Assert.Null(run.Answer.Text);
        Assert.Contains("Overloaded", run.Answer.Error, StringComparison.Ordinal);
    }

    [Fact]
    public void AClaudeCodeWithoutAnOptionTheRequestCanDoWithout_IsAskedAgain_AndOneWithoutTheToolsOptionIsRefused()
    {
        Assert.Equal("the answer", Ask("no---effort", Long).Answer.Text);
        Assert.Equal("the answer", Ask("no---max-turns no---effort", Long).Answer.Text);
        Assert.DoesNotContain("--max-turns", _stub.Given().Arguments);
        Assert.DoesNotContain("--effort", _stub.Given().Arguments);

        ClaudeRun old = Ask("no---tools", Long);
        Assert.Null(old.Answer.Text);
        Assert.Contains("too old", old.Answer.Error, StringComparison.Ordinal);
        Assert.Contains("--tools", old.Answer.Error, StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyAFileNamedClaudeExe_ByItsFullPath_IsEverStarted()
    {
        Assert.True(ClaudeRunning.MayStart(@"C:\Users\<user>\.local\bin\claude.exe"));
        Assert.False(ClaudeRunning.MayStart("claude.exe"));
        Assert.False(ClaudeRunning.MayStart(@"C:\Windows\System32\cmd.exe"));
        Assert.Contains(
            "was not found",
            ClaudeConversation.AskOnce(@"C:\nowhere\claude.exe", _stub.Folder, null, "x", Long, CancellationToken.None, null).Answer.Error,
            StringComparison.Ordinal);
    }

    /// <summary>The stub names two processes: itself and the one it started.</summary>
    private static void AssertGone(string processes)
    {
        string[] ids = processes.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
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

/// <summary>A program named claude.exe, compiled from source in a folder of its own, once for a class of tests.</summary>
public abstract class StubProgram : IDisposable
{
    protected StubProgram(string source)
    {
        Folder = Path.Combine(Path.GetTempPath(), "p-claude-stub-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Folder);
        string file = Path.Combine(Folder, "stub.cs");
        File.WriteAllText(file, source, new UTF8Encoding(false));
        T2.ClaudeCliStandIn.Compile(file, Executable);
    }

    /// <summary>
    /// Goes behind the source of a stub that answers one message after another: it reads stdin on a thread of its own, so
    /// that an interrupt is seen while the stub is busy, and it writes the answers. In C# 5, for the compiler of the .NET
    /// Framework.
    /// </summary>
    internal const string Talk = """


        internal static class Talk
        {
            private static readonly System.Collections.Concurrent.BlockingCollection<string> Lines = new System.Collections.Concurrent.BlockingCollection<string>();
            private static readonly System.IO.StreamWriter Out = new System.IO.StreamWriter(System.Console.OpenStandardOutput(), new System.Text.UTF8Encoding(false));

            /// <summary>Begins to read; after a line with this in it, it reads no more.</summary>
            public static void Start(string deafAfter)
            {
                System.Threading.Thread reader = new System.Threading.Thread(delegate()
                {
                    System.IO.StreamReader input = new System.IO.StreamReader(System.Console.OpenStandardInput(), new System.Text.UTF8Encoding(false));
                    string line;
                    do
                    {
                        line = input.ReadLine();
                        Lines.Add(line);
                        if (line != null && deafAfter != null && line.Contains(deafAfter)) System.Threading.Thread.Sleep(System.Threading.Timeout.Infinite);
                    }
                    while (line != null);
                });
                reader.IsBackground = true;
                reader.Start();
            }

            /// <summary>The next line, waited for; null once stdin is closed.</summary>
            public static string Next() { return Lines.Take(); }

            /// <summary>The same, when it comes in time.</summary>
            public static bool Next(int milliseconds, out string line) { return Lines.TryTake(out line, milliseconds); }

            public static bool IsInterrupt(string line) { return line.StartsWith("{\"type\":\"control_request\"") && line.Contains("\"interrupt\""); }

            public static void Say(string line) { Out.WriteLine(line); Out.Flush(); }

            /// <summary>What Claude Code 2.1.358 says once it was interrupted.</summary>
            public static void SayStopped()
            {
                Say("{\"type\":\"result\",\"subtype\":\"error_during_execution\",\"is_error\":true,\"terminal_reason\":\"aborted_streaming\"}");
            }
        }
        """;

    public string Folder { get; }

    public string Executable => Path.Combine(Folder, "claude.exe");

    /// <summary>The folder it runs in.</summary>
    public string EmptyFolder() => Directory.CreateDirectory(Path.Combine(Folder, "work")).FullName;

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

/// <summary>The stub that answers one message.</summary>
public sealed class ClaudeStub : StubProgram
{
    private const string Source = """
        using System;
        using System.Diagnostics;
        using System.IO;
        using System.Text;
        using System.Text.RegularExpressions;
        using System.Threading;

        internal static class Program
        {
            private static int Main(string[] args)
            {
                if (args.Length == 1 && args[0] == "sleep") { Thread.Sleep(60000); return 0; }
                // As Claude Code: a byte order mark is no part of a line of JSON, and is not left out here either.
                StreamReader input = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false), false);
                string line = input.ReadLine();
                string prompt = Regex.Match(line, "\"text\":\"([^\"]*)\"").Groups[1].Value;
                string here = AppDomain.CurrentDomain.BaseDirectory;
                StringBuilder call = new StringBuilder(Encode(Encoding.UTF8.GetBytes(Environment.CurrentDirectory)) + "\n" + Encode(Encoding.UTF8.GetBytes(line)));
                foreach (string arg in args) call.Append("\n" + Encode(Encoding.UTF8.GetBytes(arg)));
                File.WriteAllText(Path.Combine(here, "given.txt"), call.ToString());
                if (prompt.StartsWith("no-"))
                {
                    foreach (string word in prompt.Split(' '))
                    {
                        string option = word.Substring(3);
                        if (Array.IndexOf(args, option) >= 0) { Console.Error.WriteLine("error: unknown option '" + option + "'"); return 1; }
                    }
                }
                Console.WriteLine("{\"type\":\"system\",\"subtype\":\"status\"}");
                if (prompt == "silent" || prompt.StartsWith("leaves a process"))
                {
                    ProcessStartInfo start = new ProcessStartInfo(Process.GetCurrentProcess().MainModule.FileName, "sleep");
                    start.UseShellExecute = false;
                    start.CreateNoWindow = true;
                    string ids = Process.GetCurrentProcess().Id + " " + Process.Start(start).Id;
                    Console.Error.WriteLine(ids);
                    File.Delete(Path.Combine(here, "ids.txt"));
                    File.WriteAllText(Path.Combine(here, "ids.tmp"), ids);
                    File.Move(Path.Combine(here, "ids.tmp"), Path.Combine(here, "ids.txt"));
                    if (prompt == "silent") Thread.Sleep(60000);
                    if (prompt.EndsWith("no answer")) return 0;
                }
                if (prompt == "slow")
                {
                    for (int i = 0; i < 16; i++) { Thread.Sleep(500); Console.WriteLine("{\"type\":\"system\",\"subtype\":\"thinking_tokens\"}"); }
                }
                if (prompt == "noise")
                {
                    Console.WriteLine("{\"type\":\"system\",\"n\":1e999}");
                    Console.Error.WriteLine("first words");
                    for (int i = 0; i < 100; i++) Console.Error.WriteLine(new string('x', 4000));
                }
                if (prompt == "fail")
                {
                    Console.WriteLine("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"result\":\"API Error: Repeated 529 Overloaded errors.\"}");
                    return 1;
                }
                Console.WriteLine("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":false,\"result\":\"the answer\"}");
                Console.Out.Flush();
                input.ReadToEnd();
                return 0;
            }

            private static string Encode(byte[] bytes) { return "=" + Convert.ToBase64String(bytes); }
        }
        """;

    public ClaudeStub()
        : base(Source)
    {
    }

    /// <summary>What the stub was started with: its arguments, its folder and its stdin.</summary>
    public sealed record Call(IReadOnlyList<string> Arguments, string Folder, byte[] StandardInput);

    /// <summary>The last start, as the stub itself wrote it down.</summary>
    public Call Given()
    {
        byte[][] lines = File.ReadAllText(Path.Combine(Folder, "given.txt")).Split('\n').Select(l => Convert.FromBase64String(l.Substring(1))).ToArray();
        return new Call(lines.Skip(2).Select(l => Encoding.UTF8.GetString(l)).ToList(), Encoding.UTF8.GetString(lines[0]), lines[1]);
    }

    private string Processes => Path.Combine(Folder, "ids.txt");

    /// <summary>Called before a question that starts a second process, when the test wants the ids of both.</summary>
    public void ForgetProcesses() => File.Delete(Processes);

    /// <summary>
    /// The ids of the stub and of the process it started, as soon as both run; null when that takes too long.
    /// </summary>
    public string? WaitForProcesses(TimeSpan time)
    {
        for (Stopwatch clock = Stopwatch.StartNew(); clock.Elapsed < time; Thread.Sleep(100))
        {
            if (File.Exists(Processes))
            {
                return File.ReadAllText(Processes);
            }
        }

        return null;
    }
}
