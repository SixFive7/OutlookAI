// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text;
using System.Text.Json;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What a message to Claude Code looks like on its stdin.</summary>
public sealed class ClaudeBlockTests
{
    private static string Line(params ClaudeBlock[] blocks)
    {
        using var stream = new MemoryStream();
        ClaudeBlock.WriteMessage(stream, blocks);
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(24575)]
    [InlineData(24576)]
    [InlineData(24577)]
    [InlineData(100001)]
    public void AMessageIsOneLineOfJson_AndAFileArrivesByteForByte(int length)
    {
        byte[] file = Enumerable.Range(0, length).Select(i => (byte)(i * 7)).ToArray();
        string line = Line(
            ClaudeBlock.Text("quotes \" and \\ and \u0001 and\nlines, é, €, 😀"), ClaudeBlock.Picture(ContentSource.Of(file), "image/png"),
            ClaudeBlock.Pdf(ContentSource.Of(file)), ClaudeBlock.Text("last"));

        Assert.Equal(line.Length - 1, line.IndexOf('\n'));
        using JsonDocument document = JsonDocument.Parse(line);
        JsonElement message = document.RootElement.GetProperty("message");
        Assert.Equal("user", document.RootElement.GetProperty("type").GetString());
        Assert.Equal("user", message.GetProperty("role").GetString());
        JsonElement[] content = message.GetProperty("content").EnumerateArray().ToArray();
        Assert.Equal(new[] { "text", "image", "document", "text" }, content.Select(b => b.GetProperty("type").GetString()));
        Assert.Equal("quotes \" and \\ and \u0001 and\nlines, é, €, 😀", content[0].GetProperty("text").GetString());
        Assert.Equal("image/png", content[1].GetProperty("source").GetProperty("media_type").GetString());
        Assert.Equal("application/pdf", content[2].GetProperty("source").GetProperty("media_type").GetString());
        Assert.Equal("base64", content[2].GetProperty("source").GetProperty("type").GetString());
        Assert.Equal(file, content[1].GetProperty("source").GetProperty("data").GetBytesFromBase64());
        Assert.Equal(file, content[2].GetProperty("source").GetProperty("data").GetBytesFromBase64());
        Assert.Equal(content[1].GetProperty("source").GetProperty("data").GetString()!.Length, ClaudeBlock.Pdf(ContentSource.Of(file)).MediaCharacters);
    }

    [Theory]
    [InlineData("/clear", "The request:\n/clear")]
    [InlineData(" \n/compact", "The request:\n \n/compact")]
    [InlineData("a /b", "a /b")]
    public void WordsThatClaudeCodeWouldTakeForACommand_GetALineAboveThem(string words, string sent)
    {
        Assert.Equal(sent, ClaudeBlock.Text(words).Words);
    }
}

/// <summary>
/// The conversation, with a program that behaves as Claude Code 2.1.358 does with <c>--input-format stream-json</c>: it
/// answers one line after another, and stops an answer on a control request.
/// </summary>
public sealed class ClaudeConversationTests : IClassFixture<ConversationStub>
{
    private static readonly TimeSpan Long = TimeSpan.FromMinutes(5);

    private readonly ConversationStub _stub;

    public ClaudeConversationTests(ConversationStub stub)
    {
        _stub = stub;
        _stub.Forget();
    }

    private ClaudeConversation New(TimeSpan? keptFor = null, TimeSpan? stopsWithin = null) =>
        new(_stub.Executable, _stub.EmptyFolder, keptFor ?? ClaudeConversation.KeptFor, stopsWithin: stopsWithin);

    private static IReadOnlyList<ClaudeBlock> Words(string words) => new[] { ClaudeBlock.Text(words) };

    private static ClaudeRun Begin(ClaudeConversation conversation, string words, CancellationToken stop = default, TimeSpan? silence = null) =>
        conversation.Begin("opus", Words(words), silence ?? Long, stop, null);

    private static ClaudeRun GoOn(ClaudeConversation conversation, string words, CancellationToken stop = default) =>
        conversation.GoOn(Words(words), Long, stop, null);

    [Fact]
    public void OneProcessAnswersOneMessageAfterAnother_AndEndsWithTheConversation()
    {
        ClaudeConversation conversation = New();
        Assert.False(conversation.IsOpen("opus"));
        Assert.Equal("answer 1", Begin(conversation, "one").Answer.Text);
        Assert.True(conversation.IsOpen("opus"));
        Assert.False(conversation.IsOpen("sonnet"));
        Assert.Equal("answer 2", GoOn(conversation, "two").Answer.Text);
        Assert.Equal("answer 3", GoOn(conversation, "three").Answer.Text);
        Assert.Equal(new[] { "one", "two", "three" }, _stub.Messages());
        int process = Assert.Single(_stub.Processes());

        conversation.Dispose();
        Assert.False(conversation.IsOpen("opus"));
        ConversationStub.AssertGone(process);
    }

    /// <summary>
    /// Outlook's own thread disposes it, so it never waits for a Claude Code that does not leave by itself, which gets ten seconds
    /// for that.
    /// </summary>
    [Fact]
    public void DisposingOneThatDoesNotLeave_ReturnsAtOnce()
    {
        ClaudeConversation conversation = New();
        Begin(conversation, "MODE:deaf after this");
        using Process process = Process.GetProcessById(Assert.Single(_stub.Processes()));

        Stopwatch clock = Stopwatch.StartNew();
        conversation.Dispose();
        TimeSpan took = clock.Elapsed;

        Assert.False(process.HasExited, "the stand-in left by itself, so this test proves nothing");
        process.Kill();
        Assert.True(took < ClaudeRunning.Grace, "disposing took " + took);
    }

    [Fact]
    public void ANewConversation_IsANewProcess_AndTheOldOneIsGone()
    {
        using ClaudeConversation conversation = New();
        Begin(conversation, "one");
        Assert.Equal("answer 1", Begin(conversation, "two").Answer.Text);
        Assert.Equal(2, _stub.Processes().Count);
        ConversationStub.AssertGone(_stub.Processes()[0]);

        conversation.End();
        Assert.Equal(ClaudeTrouble.Conversation, GoOn(conversation, "three").Trouble);
        ConversationStub.AssertGone(_stub.Processes()[1]);
    }

    /// <summary>
    /// An interrupt that comes before Claude Code has begun does nothing, so it is given again. The stub's late mode needs
    /// three.
    /// </summary>
    [Theory]
    [InlineData("MODE:slow")]
    [InlineData("MODE:late")]
    public void StopStopsTheAnswer_AndTheConversationGoesOn(string mode)
    {
        using ClaudeConversation conversation = New();
        using var stop = new CancellationTokenSource();

        // At its first sign of life, so the message has gone: one that is stopped before that is not sent.
        ClaudeRun stopped = conversation.Begin("opus", Words(mode), Long, stop.Token, _ => stop.Cancel());
        Assert.True(stopped.Stopped);
        Assert.Equal(ClaudeProgressText.Stopped, stopped.Answer.Error);

        Assert.True(conversation.IsOpen("opus"));
        Assert.Equal("answer 2", GoOn(conversation, "two").Answer.Text);
        Assert.Single(_stub.Processes());
    }

    /// <summary>A request that is stopped before its message goes sends nothing, to a Claude Code that is there or a new one.</summary>
    [Fact]
    public void AMessageThatIsStoppedBeforeItGoes_IsNotSent()
    {
        using var stop = new CancellationTokenSource();
        using ClaudeConversation conversation = New();
        Begin(conversation, "one");
        stop.Cancel();

        Assert.True(GoOn(conversation, "two", stop.Token).Stopped);
        Assert.False(conversation.IsOpen("opus"), "its caller counts on what the message would have brought");
        Assert.True(Begin(conversation, "three", stop.Token).Stopped);
        Assert.True(ClaudeConversation.AskOnce(_stub.Executable, _stub.EmptyFolder(), "opus", "four", Long, stop.Token, null).Stopped);

        Assert.Equal(new[] { "one" }, _stub.Messages());
        Assert.Single(_stub.Processes());
    }

    /// <summary>
    /// A Claude Code that reads no more would hold a long message for good. Stop waits ten seconds for it, here one, and then ends
    /// it.
    /// </summary>
    [Fact]
    public void AClaudeThatDoesNotRead_IsEndedByStop_AlsoInTheMiddleOfALongMessage()
    {
        using ClaudeConversation conversation = New(stopsWithin: TimeSpan.FromSeconds(1));
        Begin(conversation, "MODE:deaf after this");
        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(1));
        Stopwatch clock = Stopwatch.StartNew();
        ClaudeRun run = conversation.GoOn(
            new[] { ClaudeBlock.Pdf(ContentSource.Of(new byte[5000000])), ClaudeBlock.Text("two") }, Long, stop.Token, null);

        Assert.True(run.Stopped);
        Assert.True(clock.Elapsed < TimeSpan.FromSeconds(30), "Stop took " + clock.Elapsed);
        Assert.False(conversation.IsOpen("opus"));
        ConversationStub.AssertGone(Assert.Single(_stub.Processes()));
    }

    [Fact]
    public void ASilentOne_IsEnded_AndSaysSo()
    {
        using ClaudeConversation conversation = New();
        ClaudeRun run = Begin(conversation, "MODE:slow", silence: TimeSpan.FromSeconds(2));
        Assert.False(run.Stopped);
        Assert.Equal(ClaudeTrouble.Other, run.Trouble);
        Assert.StartsWith("Claude Code gave no sign of life for 2 seconds", run.Answer.Error, StringComparison.Ordinal);
        Assert.False(conversation.IsOpen("opus"));
        ConversationStub.AssertGone(Assert.Single(_stub.Processes()));
    }

    /// <summary>
    /// After a failure Claude Code goes on without the files of that message, and after it refused one file, without any of
    /// them. So the conversation ends, and the next message begins a new one.
    /// </summary>
    [Theory]
    [InlineData("MODE:fail", false, ClaudeTrouble.Conversation)]
    [InlineData("MODE:die", false, ClaudeTrouble.Conversation)]
    [InlineData("MODE:removed", true, ClaudeTrouble.None)]
    public void AMessageThatFailed_EndsTheConversation(string mode, bool answered, ClaudeTrouble trouble)
    {
        using ClaudeConversation conversation = New();
        Begin(conversation, "one");
        ClaudeRun run = GoOn(conversation, mode);
        Assert.Equal(answered, run.Answer.Text != null);
        Assert.Equal(trouble, run.Trouble);
        Assert.False(conversation.IsOpen("opus"));
        ConversationStub.AssertGone(Assert.Single(_stub.Processes()));
    }

    [Fact]
    public void AProcessThatWentAwayBetweenTwoMessages_IsNoticed()
    {
        using ClaudeConversation conversation = New();
        Begin(conversation, "one");
        using (Process process = Process.GetProcessById(Assert.Single(_stub.Processes())))
        {
            process.Kill();
            Assert.True(process.WaitForExit(10000), "the stub did not end");
        }

        Assert.False(conversation.IsOpen("opus"));
        Assert.Equal(ClaudeTrouble.Conversation, GoOn(conversation, "two").Trouble);
        Assert.Equal("answer 1", Begin(conversation, "two").Answer.Text);
    }

    [Fact]
    public void ItEndsByItself_WhenNothingIsAskedForTheTimeItIsKept()
    {
        using ClaudeConversation conversation = New(TimeSpan.FromSeconds(3));
        Begin(conversation, "one");
        Thread.Sleep(1500);
        Stopwatch sinceTheSecond = Stopwatch.StartNew();
        Assert.Equal("answer 2", GoOn(conversation, "two").Answer.Text);
        Thread.Sleep(2000);

        // Over three seconds after the first answer and under three after the second. A PC that stood still in between proves
        // nothing either way.
        bool open = conversation.IsOpen("opus");
        Assert.True(open || sinceTheSecond.Elapsed >= TimeSpan.FromSeconds(3), "an answer begins the time anew");
        ConversationStub.AssertGone(Assert.Single(_stub.Processes()), TimeSpan.FromSeconds(20));
        Assert.False(conversation.IsOpen("opus"));
    }

    [Fact]
    public async Task DisposingItWhileItAnswers_DoesNotWaitForTheAnswer_AndEndsIt()
    {
        ClaudeConversation conversation = New();
        Task<ClaudeRun> asking = Task.Run(() => Begin(conversation, "MODE:slow"));
        int process = _stub.WaitForProcess();

        // By itself this answer never comes.
        conversation.Dispose();
        Assert.True((await asking.WaitAsync(TimeSpan.FromSeconds(30))).Stopped);
        ConversationStub.AssertGone(process);
    }

    [Fact]
    public async Task EndingItWhileItAnswers_LetsTheAnswerCome()
    {
        using ClaudeConversation conversation = New();
        Task<ClaudeRun> asking = Task.Run(() => Begin(conversation, "MODE:pause"));
        int process = _stub.WaitForProcess();
        conversation.End();
        Assert.Equal("answer 1", (await asking.WaitAsync(TimeSpan.FromSeconds(30))).Answer.Text);
        Assert.False(conversation.IsOpen("opus"));
        ConversationStub.AssertGone(process);
    }

    [Fact]
    public void AClaudeCodeWithoutAnOption_IsAskedAgainOrIsTooOld_AsForASingleQuestion()
    {
        _stub.DoesNotKnow("--effort");
        using ClaudeConversation conversation = New();
        Assert.Equal("answer 1", Begin(conversation, "one").Answer.Text);
        Assert.Equal("answer 2", GoOn(conversation, "two").Answer.Text);

        _stub.DoesNotKnow("--input-format");
        ClaudeRun old = Begin(conversation, "one");
        Assert.Contains("--input-format", old.Answer.Error, StringComparison.Ordinal);
        Assert.Contains("too old", old.Answer.Error, StringComparison.Ordinal);
    }

    /// <summary>
    /// What it says and what goes wrong come by two ways, and the end of the one says nothing of the other: the line that
    /// names the option can be the last thing to come.
    /// </summary>
    [Fact]
    public void TheReasonThatComesAfterTheEndOfItsOutput_IsReadAllTheSame()
    {
        _stub.DoesNotKnow("--effort", saysSoLate: true);
        using ClaudeConversation conversation = New();

        ClaudeRun run = Begin(conversation, "one");

        Assert.Null(run.Answer.Error);
        Assert.Equal("answer 1", run.Answer.Text);
    }
}

/// <summary>
/// The conversation about one draft: the first message holds everything, a later one only what is new. When the conversation
/// cannot go on, a new one begins, and the person notices nothing.
/// </summary>
public sealed class DraftConversationTests : IClassFixture<ConversationStub>
{
    private readonly ConversationStub _stub;
    private readonly List<string> _pane = new();

    public DraftConversationTests(ConversationStub stub)
    {
        _stub = stub;
        _stub.Forget();
    }

    private static DraftFile Pdf(string name, byte seed, int size = 100, int pages = 1) =>
        DraftFile.Pdf(name, size, ContentSource.Of(Enumerable.Repeat(seed, size).ToArray()), pages);

    private DraftConversation New() => new(_stub.Executable, _stub.EmptyFolder);

    private ClaudeRun Ask(
        DraftConversation conversation, string words, IReadOnlyList<DraftFile>? files, string model = "opus", CancellationToken stop = default, Action<string?>? progress = null) =>
        conversation.Ask(model, () => files, first => (first ? "ALL " : "") + words, TimeSpan.FromMinutes(5), stop, progress, _pane.Add);

    [Fact]
    public void ALaterPressBringsOnlyWhatIsNew_AndTheRequestIsToldWhetherItIsTheFirst()
    {
        using DraftConversation conversation = New();
        DraftFile offer = Pdf("offerte.pdf", 1);
        Assert.Equal("answer 1", Ask(conversation, "one", new[] { offer }).Answer.Text);
        Assert.Equal("answer 2", Ask(conversation, "two", new[] { offer }).Answer.Text);
        Assert.Equal("answer 3", Ask(conversation, "three", new[] { offer, Pdf("prijs.pdf", 2) }).Answer.Text);

        Assert.Equal(new[] { "ALL one", "two", "three" }, _stub.Messages());
        Assert.Equal(new[] { 1, 0, 1 }, _stub.Files());
        Assert.Equal(new[] { "offerte.pdf goes to Claude.", "offerte.pdf was already sent.", "prijs.pdf goes to Claude. offerte.pdf was already sent." }, _pane);
        Assert.Single(_stub.Processes());
    }

    /// <summary>Two mails are open and ask at the same time: each answer brings its own warning, about the model it was asked of.</summary>
    [Fact]
    public void AWarningAboutTheModel_GoesWithTheAnswerItIsAbout()
    {
        using DraftConversation one = New();
        using DraftConversation other = New();
        ClaudeRun warned = Ask(one, "MODE:another-model", null, model: "opus");
        ClaudeRun plain = Ask(other, "two", null, model: "sonnet");

        Assert.Equal(("answer 1", "answer 1"), (warned.Answer.Text, plain.Answer.Text));
        Assert.Contains("(opus)", warned.ModelWarning, StringComparison.Ordinal);
        Assert.EndsWith("It said: Switched to another model", warned.ModelWarning, StringComparison.Ordinal);
        Assert.Null(plain.ModelWarning);
    }

    [Fact]
    public void AnotherModelAndTheSwitch_EachBeginANewConversation_AndADraftWithoutFilesCanGetThemLater()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("offerte.pdf", 1) };
        Ask(conversation, "new", null);
        Ask(conversation, "two", files);
        Assert.Single(_stub.Processes());
        Ask(conversation, "three", null);
        Assert.Equal(2, _stub.Processes().Count);
        Ask(conversation, "four", null);
        Assert.Equal(2, _stub.Processes().Count);
        Ask(conversation, "five", files, model: "sonnet");
        Assert.Equal(3, _stub.Processes().Count);

        Assert.Equal(new[] { "ALL new", "two", "ALL three", "four", "ALL five" }, _stub.Messages());
        Assert.Equal(new[] { 0, 1, 0, 0, 1 }, _stub.Files());
    }

    [Theory]
    [InlineData("MODE:die-later")]
    [InlineData("MODE:fail-later")]
    [InlineData("MODE:full-later")]
    public void WhenAConversationCannotGoOn_EverythingIsSentAgain_WithoutAnError(string mode)
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("offerte.pdf", 1), Pdf("prijs.pdf", 2) };
        Ask(conversation, "one", files);
        Assert.Equal("answer 1", Ask(conversation, mode, files).Answer.Text);
        Assert.Equal(2, _stub.Processes().Count);
        Assert.Equal(new[] { 2, 0, 2 }, _stub.Files());
        Assert.Equal("ALL " + mode, _stub.Messages()[2]);
    }

    [Fact]
    public void AFailureThatANewConversationCannotMend_IsTheAnswer_AfterOneTry()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("offerte.pdf", 1) };
        Assert.Contains("could not complete", Ask(conversation, "MODE:fail", files).Answer.Error, StringComparison.Ordinal);
        Assert.Single(_stub.Processes());
        Assert.Equal(ClaudeTrouble.Other, Ask(conversation, "MODE:signed-out", files).Trouble);
        Assert.Equal(2, _stub.Processes().Count);
    }

    [Fact]
    public void WhatIsTooMuchForClaude_LeavesOutTheHeaviest_AndSaysSo()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("klein.pdf", 1, pages: 2), Pdf("groot.pdf", 2, pages: 500), Pdf("midden.pdf", 3, pages: 20) };
        ClaudeRun run = Ask(conversation, "MODE:full-over-2", files);
        Assert.Equal("answer 1", run.Answer.Text);
        Assert.Equal("Claude got only the name of groot.pdf (100 B, more than Claude takes at once).", run.FileNotice);
        Assert.Equal(new[] { 3, 2 }, _stub.Files());
        Assert.Equal("klein.pdf and midden.pdf go to Claude. Only by name: groot.pdf (100 B, more than Claude takes at once).", _pane[^1]);

        conversation.Told();
        _pane.Clear();
        Assert.Equal("answer 2", Ask(conversation, "two", files).Answer.Text);
        Assert.Equal("klein.pdf and midden.pdf were already sent.", Assert.Single(_pane));
        Assert.Equal(0, _stub.Files()[^1]);
    }

    [Fact]
    public void WhatAnthropicRefusesForAnotherReason_GoesOnceMoreWithLess_ThenByNameOnly()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("a.pdf", 1, pages: 300), Pdf("b.pdf", 2), Pdf("c.pdf", 3) };
        Assert.Equal("answer 1", Ask(conversation, "MODE:refuse-any", files).Answer.Text);
        Assert.Equal(new[] { 3, 2, 0 }, _stub.Files());
        Assert.StartsWith("Only by name: a.pdf (100 B, Claude did not take it), b.pdf", _pane[^1], StringComparison.Ordinal);
    }

    [Fact]
    public void AFileThatClaudeCouldNotRead_IsNamed_AndGoesByNameFromThenOn()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("kapot.pdf", 1) };
        ClaudeRun run = Ask(conversation, "MODE:removed", files);
        Assert.Equal("answer 1", run.Answer.Text);
        Assert.Equal("Claude could not read kapot.pdf, so this answer does without it.", run.FileNotice);

        Assert.Equal("Claude got only the name of kapot.pdf (100 B, Claude did not take it).", Ask(conversation, "two", files).FileNotice);
        conversation.Told();
        Assert.Null(Ask(conversation, "three", files).FileNotice);
        Assert.Equal("Only by name: kapot.pdf (100 B, Claude did not take it).", _pane[1]);
        Assert.Equal(new[] { 1, 0, 0 }, _stub.Files());
        Assert.Equal(2, _stub.Processes().Count);
    }

    /// <summary>It can be one that went along with an earlier message; nothing tells which, and the person has to know all the same.</summary>
    [Fact]
    public void AFileOfAnEarlierMessageThatClaudeCouldNotRead_IsToldToo()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("offerte.pdf", 1) };
        Assert.Null(Ask(conversation, "one", files).FileNotice);

        ClaudeRun run = Ask(conversation, "MODE:removed", files);

        Assert.Equal("answer 2", run.Answer.Text);
        Assert.Equal("Claude could not read a picture or a PDF of this mail, so this answer does without it.", run.FileNotice);
    }

    [Fact]
    public void WhatWentAlongWithAStoppedMessage_IsNotSentAgain()
    {
        using DraftConversation conversation = New();
        DraftFile[] files = { Pdf("offerte.pdf", 1) };
        using var stop = new CancellationTokenSource();
        Assert.True(Ask(conversation, "MODE:slow", files, stop: stop.Token, progress: _ => stop.Cancel()).Stopped);
        Ask(conversation, "two", files);
        Assert.Equal(new[] { 1, 0 }, _stub.Files());
        Assert.Single(_stub.Processes());

        Assert.True(Ask(conversation, "three", files, stop: stop.Token).Stopped);
        Assert.Equal(2, _stub.Messages().Count);
    }
}

/// <summary>
/// The stub that answers one message after another. The last words of a message say how it behaves. It writes down which
/// processes there were and which messages they got, and the tests read that.
/// </summary>
public sealed class ConversationStub : StubProgram
{
    private const string Source = """
        using System;
        using System.Diagnostics;
        using System.IO;
        using System.Runtime.InteropServices;
        using System.Text.RegularExpressions;
        using System.Threading;

        internal static class Program
        {
            private static readonly string Here = AppDomain.CurrentDomain.BaseDirectory;

            [DllImport("kernel32.dll")]
            private static extern IntPtr GetStdHandle(int which);

            [DllImport("kernel32.dll")]
            private static extern bool SetHandleInformation(IntPtr handle, int which, int to);

            private static int Main(string[] args)
            {
                string unknown = Path.Combine(Here, "unknown.txt");
                if (args.Length == 1 && args[0] == "says-so-late")
                {
                    Thread.Sleep(1000);
                    Console.Error.WriteLine("error: unknown option '" + File.ReadAllText(unknown) + "'");
                    return 0;
                }

                if (File.Exists(unknown) && Array.IndexOf(args, File.ReadAllText(unknown)) >= 0)
                {
                    if (File.Exists(Path.Combine(Here, "late.txt")))
                    {
                        // One that gets the error output and not the output, which ends with this process.
                        SetHandleInformation(GetStdHandle(-11), 1, 0);
                        Process.Start(new ProcessStartInfo(Process.GetCurrentProcess().MainModule.FileName, "says-so-late") { UseShellExecute = false, RedirectStandardOutput = true });
                    }
                    else
                        Console.Error.WriteLine("error: unknown option '" + File.ReadAllText(unknown) + "'");
                    return 1;
                }

                File.AppendAllText(Path.Combine(Here, "processes.txt"), Process.GetCurrentProcess().Id + "\n");
                Talk.Start("MODE:deaf");
                int answers = 0;
                string line;
                while ((line = Talk.Next()) != null)
                {
                    if (Talk.IsInterrupt(line)) continue;
                    int files = Regex.Matches(line, "\"type\":\"(image|document)\"").Count;
                    MatchCollection texts = Regex.Matches(line, "\"text\":\"([^\"]*)\"");
                    string words = texts[texts.Count - 1].Groups[1].Value;
                    File.AppendAllText(Path.Combine(Here, "lines.txt"), line + "\n");
                    File.AppendAllText(Path.Combine(Here, "messages.txt"), files + " " + words + "\n");
                    answers++;
                    Talk.Say("{\"type\":\"system\",\"subtype\":\"status\",\"status\":\"requesting\"}");
                    if (words.Contains("MODE:pause")) Thread.Sleep(3000);
                    if (words.Contains("MODE:slow") || words.Contains("MODE:late"))
                    {
                        for (int i = words.Contains("MODE:late") ? 3 : 1; i > 0; )
                        {
                            string next = Talk.Next();
                            if (next == null) return 0;
                            if (Talk.IsInterrupt(next)) i--;
                        }
                        Talk.SayStopped();
                        continue;
                    }
                    if (words.EndsWith("MODE:die") || (words.Contains("MODE:die-later") && answers > 1)) return 3;
                    if (words.EndsWith("MODE:fail") || (words.Contains("MODE:fail-later") && answers > 1))
                    {
                        Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"result\":\"something new\"}");
                        continue;
                    }
                    if (words.Contains("MODE:signed-out"))
                    {
                        Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"api_error_status\":401,\"result\":\"Please run /login\"}");
                        continue;
                    }
                    if ((words.Contains("MODE:full-later") && answers > 1) || (words.Contains("MODE:full-over-2") && files > 2))
                    {
                        Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"api_error\":\"prompt_too_long\",\"result\":\"Prompt is too long\"}");
                        continue;
                    }
                    if (words.Contains("MODE:refuse-any") && files > 0)
                    {
                        Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"api_error_status\":400,\"result\":\"API Error: 400\"}");
                        continue;
                    }
                    if (words.Contains("MODE:another-model"))
                        Talk.Say("{\"type\":\"system\",\"subtype\":\"model_fallback\",\"content\":\"Switched to another model\"}");
                    if (words.Contains("MODE:removed"))
                        Talk.Say("{\"type\":\"assistant\",\"is_api_error_message\":true,\"api_error\":\"media_removed\",\"api_error_params\":{\"media\":\"document\"}}");
                    Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":false,\"result\":\"answer " + answers + "\"}");
                }
                return 0;
            }
        }
        """;

    public ConversationStub()
        : base(Source + Talk)
    {
    }

    private string Unknown => Path.Combine(Folder, "unknown.txt");

    /// <summary>Called before each test.</summary>
    public void Forget()
    {
        foreach (string file in new[] { "processes.txt", "messages.txt", "lines.txt", "unknown.txt", "late.txt" })
        {
            File.Delete(Path.Combine(Folder, file));
        }
    }

    /// <summary>Makes the stub refuse this option as unknown; late means a second after its output has ended.</summary>
    public void DoesNotKnow(string option, bool saysSoLate = false)
    {
        File.WriteAllText(Unknown, option);
        if (saysSoLate)
        {
            File.WriteAllText(Path.Combine(Folder, "late.txt"), "");
        }
    }

    /// <summary>The processes there were, in order.</summary>
    public IReadOnlyList<int> Processes() => Lines("processes.txt").Select(l => int.Parse(l, System.Globalization.CultureInfo.InvariantCulture)).ToList();

    /// <summary>The words of every message, in order.</summary>
    public IReadOnlyList<string> Messages() => Lines("messages.txt").Select(l => l.Substring(l.IndexOf(' ') + 1)).ToList();

    /// <summary>How many pictures and PDFs each message had.</summary>
    public IReadOnlyList<int> Files() => Lines("messages.txt").Select(l => int.Parse(l.Split(' ')[0], System.Globalization.CultureInfo.InvariantCulture)).ToList();

    /// <summary>What a message was made of, in order: the words of a text, or the media type of a picture or a PDF.</summary>
    public IReadOnlyList<string> Blocks(int message) =>
        SentMessage.Of(Lines("lines.txt")[message]).Blocks.Select(block => block.Words ?? block.MediaType).ToList();

    /// <summary>The first process, once it has got a message.</summary>
    public int WaitForProcess()
    {
        for (Stopwatch clock = Stopwatch.StartNew(); clock.Elapsed < TimeSpan.FromSeconds(30); Thread.Sleep(50))
        {
            if (File.Exists(Path.Combine(Folder, "messages.txt")))
            {
                return Processes()[0];
            }
        }

        throw new InvalidOperationException("the stub got no message");
    }

    public static void AssertGone(int id, TimeSpan? within = null)
    {
        try
        {
            using Process process = Process.GetProcessById(id);
            Assert.True(process.WaitForExit((int)(within ?? TimeSpan.FromSeconds(15)).TotalMilliseconds), "process " + id + " is still running");
        }
        catch (ArgumentException)
        {
            // Gone already.
        }
    }

    private string[] Lines(string file)
    {
        string path = Path.Combine(Folder, file);
        return File.Exists(path) ? File.ReadAllLines(path) : Array.Empty<string>();
    }
}
