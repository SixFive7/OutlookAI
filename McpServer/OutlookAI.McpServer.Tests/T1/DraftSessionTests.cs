// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The requests about one open draft from end to end, against the stub that plays Claude Code: what each message brings of
/// the text, the pictures and the attachments.
/// </summary>
public sealed class DraftSessionTests : IClassFixture<ConversationStub>
{
    private readonly ConversationStub _stub;
    private readonly List<string> _pane = new();

    /// <summary>What was drawn, by the first byte of each picture.</summary>
    private readonly List<byte> _drawn = new();

    public DraftSessionTests(ConversationStub stub)
    {
        _stub = stub;
        _stub.Forget();
    }

    private DraftSession New() => new(_stub.Executable, _stub.EmptyFolder, Draw, new DraftPrompt(section => "RULE " + section));

    private DrawnPicture? Draw(ContentSource picture, PictureView visible)
    {
        _drawn.Add(picture.Start(1)[0]);
        return new DrawnPicture(picture.ToArray(), "image/png", 10, 10, 1);
    }

    private static DraftSource Picture(string name, byte seed) => DraftSource.Object(name, "picture", ContentSource.Of(new[] { seed }), PictureView.Whole);

    private static DraftSource Note(string name, string text) => DraftSource.Attachment(name, ContentSource.Of(Encoding.UTF8.GetBytes(text)));

    private static DraftRound Round(string text, params DraftSource[]? files) =>
        DraftRound.First(new DraftVersion(text, "", "Are you there?", files: files), startsOver: false);

    private string? Ask(DraftSession session, string label, DraftRound round) =>
        session.Ask("opus", label, round, () => true, TimeSpan.FromMinutes(5), CancellationToken.None, null, _pane.Add).Answer.Text;

    [Fact]
    public void TheFirstPressBringsEverything_AndASecondOneOnlyWhatIsNew()
    {
        using DraftSession session = New();
        DraftRound first = Round("See [[picture:1 9x9]]", Picture("picture:1", 1), Note("note.txt", "Bring it."));
        Assert.Equal("answer 1", Ask(session, "Fix it", first));
        session.Edited("Fix it", first, "answer 1");

        IReadOnlyList<string> sent = _stub.Blocks(0);
        Assert.Equal(4, sent.Count);
        Assert.EndsWith("picture:1:\n", sent[0], StringComparison.Ordinal);
        Assert.Equal("image/png", sent[1]);
        Assert.Contains("Bring it.", sent[2], StringComparison.Ordinal);
        Assert.Contains("RULE Preamble", sent[3], StringComparison.Ordinal);
        Assert.Contains("Are you there?", sent[3], StringComparison.Ordinal);

        Assert.Equal("answer 2", Ask(session, "Shorten", Round("answer 1", Picture("picture:1", 1), Note("note.txt", "Bring it."), Note("new.txt", "And this."))));
        sent = _stub.Blocks(1);
        Assert.Equal(2, sent.Count);
        Assert.Contains("And this.", sent[0], StringComparison.Ordinal);
        Assert.Contains("Unchanged since the last time: picture:1, note.txt.", sent[0], StringComparison.Ordinal);
        Assert.DoesNotContain("Bring it.", sent[0], StringComparison.Ordinal);
        Assert.DoesNotContain("RULE", sent[1], StringComparison.Ordinal);
        Assert.DoesNotContain("Edit History", sent[1], StringComparison.Ordinal);
        Assert.Contains("Action: Shorten", sent[1], StringComparison.Ordinal);

        Assert.Equal(new[] { "1 picture and note.txt go to Claude.", "new.txt goes to Claude. 1 picture and note.txt were already sent." }, _pane);
        Assert.Single(_drawn);
        Assert.Single(_stub.Processes());
    }

    [Fact]
    public void AConversationThatCannotGoOn_IsBegunAgainWithEverything_TheEarlierEditsAmongIt()
    {
        using DraftSession session = New();
        DraftRound first = Round("one", Picture("picture:1", 1));
        Ask(session, "Fix it", first);
        session.Edited("Fix it", first, "the first answer");
        Assert.Equal("answer 1", Ask(session, "MODE:fail-later", Round("MODE:fail-later", Picture("picture:1", 1))));

        Assert.Equal(3, _stub.Messages().Count);
        IReadOnlyList<string> again = _stub.Blocks(2);
        Assert.Equal("image/png", again[1]);
        Assert.Contains("RULE Preamble", again[^1], StringComparison.Ordinal);
        Assert.Contains("the first answer", again[^1], StringComparison.Ordinal);
        Assert.Contains("Are you there?", again[^1], StringComparison.Ordinal);
    }

    /// <summary>A new email, and every request while the switch is off: the draft was read without them.</summary>
    [Fact]
    public void ADraftReadWithoutItsFiles_SendsNoneAndSaysNothing()
    {
        using DraftSession session = New();
        Ask(session, "Fix it", Round("one", null));
        Assert.Single(_stub.Blocks(0));
        Assert.Equal(new[] { "" }, _pane);
    }

    /// <summary>
    /// The switch goes off while the draft's files are made ready, and while Claude is at work and the request is made again: what
    /// was read stays here, and a conversation that has files ends.
    /// </summary>
    [Fact]
    public void ANoThatIsGivenWhileARequestRuns_HoldsForTheNextMessage()
    {
        using DraftSession session = New();
        bool may = false;
        ClaudeRun Say(string text, string label) => session.Ask(
            "opus", label, Round(text, Picture("picture:1", 1)), () => may, TimeSpan.FromMinutes(5), CancellationToken.None, null, _pane.Add);

        Assert.Equal("answer 1", Say("one", "Fix it").Answer.Text);
        Assert.Single(_stub.Blocks(0));

        may = true;
        Assert.Equal("answer 2", Say("two", "Fix it").Answer.Text);
        Assert.Equal("image/png", _stub.Blocks(1)[1]);

        may = false;
        Assert.Equal("answer 1", Say("three", "Fix it").Answer.Text);
        Assert.Single(_stub.Blocks(2));
        Assert.Equal(2, _stub.Processes().Count);
        Assert.Equal(new[] { "", "1 picture goes to Claude.", "" }, _pane);
    }

    /// <summary>Anthropic refuses the first message, and the person says no before the second try.</summary>
    [Fact]
    public void ANoThatComesBetweenTwoTries_HoldsForTheSecond()
    {
        using DraftSession session = New();
        int asked = 0;
        ClaudeRun run = session.Ask(
            "opus", "MODE:refuse-any", Round("MODE:refuse-any", Note("a.txt", "one"), Picture("picture:1", 1), Picture("picture:2", 2)), () => ++asked == 1,
            TimeSpan.FromMinutes(5), CancellationToken.None, null, null);

        Assert.Equal("answer 1", run.Answer.Text);
        Assert.Equal(new[] { 2, 0 }, _stub.Files());
        Assert.Single(_stub.Blocks(1));
    }

    [Fact]
    public void ARequestThatIsStopped_ReadsNoMoreFiles()
    {
        using DraftSession session = New();
        using var stop = new CancellationTokenSource();
        stop.Cancel();
        Assert.True(session.Ask("opus", "Fix it", Round("one", Picture("picture:1", 1)), () => true, TimeSpan.FromMinutes(5), stop.Token, null, null).Stopped);
        Assert.Empty(_drawn);
        Assert.Empty(_stub.Processes());
    }

    /// <summary>The pane says which files go before they do, and a person who reads that can press Stop.</summary>
    [Fact]
    public void AStopWhileThePaneSaysWhatGoes_SendsNothing()
    {
        using DraftSession session = New();
        using var stop = new CancellationTokenSource();
        ClaudeRun run = session.Ask(
            "opus", "Fix it", Round("one", Picture("picture:1", 1)), () => true, TimeSpan.FromMinutes(5), stop.Token, null, _ => stop.Cancel());

        Assert.True(run.Stopped);
        Assert.Empty(_stub.Messages());
        Assert.Empty(_stub.Processes());
    }

    /// <summary>A file that only its name went of is said again until an answer with that word is in the draft.</summary>
    [Fact]
    public void WhatWentByNameOnly_IsSaidAgain_UntilAnAnswerIsInTheDraft()
    {
        using DraftSession session = New();
        DraftRound round = Round("one", DraftSource.ByName("a.msg", false, 9, "mail", "an attached mail"));
        string? Notice(string label) =>
            session.Ask("opus", label, round, () => true, TimeSpan.FromMinutes(5), CancellationToken.None, null, null).FileNotice;

        Assert.Equal("Claude got only the name of a.msg (9 B, an attached mail).", Notice("Fix it"));
        Assert.Equal("Claude got only the name of a.msg (9 B, an attached mail).", Notice("Fix it"));
        session.Edited("Fix it", round, "answer 2");
        Assert.Null(Notice("Shorten"));
    }
}
