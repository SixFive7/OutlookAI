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
        session.Ask("opus", label, round, TimeSpan.FromMinutes(5), CancellationToken.None, null, _pane.Add).Answer.Text;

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

    [Theory]
    [InlineData(null, true)]
    [InlineData(1, true)]
    [InlineData(0, false)]
    public void TheSwitchIsOn_UnlessItWasUnticked(int? stored, bool on)
    {
        Assert.Equal(on, DraftSession.GivesFiles(stored));
    }

    [Theory]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    public void AnEditGetsFilesWhileTheSwitchIsOn_AndANewEmailNever(bool switchedOn, bool startsOver, bool gets)
    {
        Assert.Equal(gets, DraftSession.RequestGetsFiles(switchedOn, startsOver));
    }

    [Fact]
    public void ARequestThatIsStopped_ReadsNoMoreFiles()
    {
        using DraftSession session = New();
        using var stop = new CancellationTokenSource();
        stop.Cancel();
        Assert.True(session.Ask("opus", "Fix it", Round("one", Picture("picture:1", 1)), TimeSpan.FromMinutes(5), stop.Token, null, null).Stopped);
        Assert.Empty(_drawn);
        Assert.Empty(_stub.Processes());
    }
}
