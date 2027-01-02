// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in starts a Claude Code process for a request and for nothing else: not as Outlook starts, not ahead of the next
/// request, and not when the settings change. The process of a draft stays for the next request about that draft, and asks
/// the model nothing until then. Only Visual Studio can build the add-in, so these tests read its source; T2
/// <c>LivePaneTests</c> drives the pane in Outlook and counts the processes.
/// </summary>
public sealed class ClaudeServiceProcessTests
{
    private const string ServicePath = "Services/ClaudeServices.cs";

    private static string[] ServiceLines() =>
        SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Services", "ClaudeServices.cs")));

    [Fact]
    public void AClaudeCodeProcess_IsStartedByARequestAlone()
    {
        string[] lines = ServiceLines();
        string code = SourceText.CodeOnly(string.Join("\n", lines));

        // Two ways: a request about a draft, in the draft's own conversation, and the choice of a signature, a question by
        // itself. The build lets only ClaudeRunning in Core start the program, and that happens at the first request.
        Assert.DoesNotContain("Process.Start(", code, StringComparison.Ordinal);
        Assert.Equal(1, Occurrences(code, "ClaudeConversation.AskOnce("));
        Assert.Equal(1, Occurrences(code, "session.Ask("));
        string choice = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static async Task<string> SelectSignatureAsync(", "        ", ServicePath));
        Assert.Contains("ClaudeConversation.AskOnce(ClaudePath, ClaudeWorkFolder.Prepare(), ModelToSend,", choice, StringComparison.Ordinal);
        string session = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static DraftSession NewSession(", "        ", ServicePath));
        Assert.Contains("new DraftSession(ClaudePath, ClaudeWorkFolder.Prepare, PictureDrawing.Draw)", session, StringComparison.Ordinal);
    }

    /// <summary>
    /// "Draft new email" gives Claude no picture and no attachment, and neither does a request while the person has the
    /// switch off. The switch is read once for a request, so turning it meanwhile changes nothing for the later rounds.
    /// </summary>
    [Fact]
    public void ANewEmailAndASwitchThatIsOff_ReadNoFilesOfTheDraft()
    {
        string pane = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        Assert.Contains("withFiles = !freshDraft && ClaudeService.GiveDraftFiles;", pane, StringComparison.Ordinal);
        Assert.Equal(1, Occurrences(pane, "ClaudeService.GiveDraftFiles"));
        Assert.Equal(1, Occurrences(pane, "ReadDraftVersion(doc, selection, withFiles ? session : null)"));
        Assert.Matches(@"if \(!withFiles\)\s*first = DraftRound\.First\(ReadDraftVersion\(doc, selection, null\), startsOver: freshDraft\);", pane);
        Assert.Equal(3, Occurrences(pane, "ReadDraftVersion("));
        Assert.Contains("filesFor == null ? null : WithTheMail(item => filesFor.ReadFiles(doc, item))", pane, StringComparison.Ordinal);
        Assert.Equal(1, Occurrences(pane, ".ReadFiles("));

        // Files are read ahead only for a request that gets files.
        Assert.Equal(1, Occurrences(pane, ".ReadFilesAhead("));
        Assert.True(pane.IndexOf("if (first == null)", StringComparison.Ordinal) < pane.IndexOf(".ReadFilesAhead(", StringComparison.Ordinal));
    }

    /// <summary>
    /// "Draft new email" starts over, because what stands in the draft would steer the new one. Neither the draft nor the
    /// earlier turns go into its request, and when the draft holds something, the person is asked before anything is cleared.
    /// What a request gets of the draft is in <see cref="DraftRoundTests"/>; this holds that the pane takes it from there
    /// alone.
    /// </summary>
    [Fact]
    public void ANewDraftSendsNeitherTheDraftNorTheEarlierTurns_AndAsksBeforeItClearsThem()
    {
        const string panePath = "TaskPane/AITaskPane.cs";
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string click = SourceText.CodeOnly(SourceText.MemberBody(pane, "private async void btnDraft_Click(", "        ", panePath));
        int asks = click.IndexOf("if (!MayReplaceDraft())", StringComparison.Ordinal);
        int clears = click.IndexOf("EndSession();", StringComparison.Ordinal);
        int marks = click.IndexOf("_freshDraft = true;", StringComparison.Ordinal);
        Assert.True(asks >= 0 && asks < clears && clears < marks && marks < click.IndexOf("await ProcessAction(", StringComparison.Ordinal), click);

        string action = SourceText.CodeOnly(SourceText.MemberBody(pane, "private async Task ProcessAction(", "        ", panePath));
        Assert.Contains("first = DraftRound.First(ReadDraftVersion(doc, selection, null), startsOver: freshDraft);", action, StringComparison.Ordinal);
        Assert.Contains("withFiles = !freshDraft && ", action, StringComparison.Ordinal); // so the other First, which says false, is no new draft's
        Assert.Matches(@"DraftRound\.RunAsync\(\s*first,\s*ask: round => AskForDraftAsync\(session, actionLabel, round, stop, progress\),\s*onOutlooksThread: InvokeOnUI,\s*isFree: MailIsFree,", action);
        string ask = SourceText.CodeOnly(SourceText.MemberBody(pane, "private async Task<string> AskForDraftAsync(", "        ", panePath));
        Assert.Contains("ClaudeService.EditAsync(session, actionLabel, round, stop, progress, ", ask, StringComparison.Ordinal);
    }

    /// <summary>
    /// Every call of an edit goes through <c>DraftRound.RunAsync</c>. That puts an answer in only when the draft is still the
    /// one it was made for, and tells a later call what changed since the one before.
    /// </summary>
    [Fact]
    public void AnEditsAnswerGoesInOnlyThroughTheRounds_AndALaterCallIsToldWhatChanged()
    {
        string pane = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        Assert.Equal(1, Occurrences(pane, "DraftRound.RunAsync("));
        Assert.Equal(1, Occurrences(pane, "ClaudeService.EditAsync("));
        Assert.Equal(1, Occurrences(pane, "put: (round, answer) => PutAnswerIntoDraft("));
        Assert.Equal(2, Occurrences(pane, "PutAnswerIntoDraft("));
        Assert.Equal(2, Occurrences(pane, "WriteAnswerToDocument("));
        Assert.Matches(@"read = \(\) =>\s*\{\s*selection\?\.ReadAgain\(doc\);\s*return ReadDraftVersion\(doc, selection, withFiles \? session : null\);\s*\};", pane);
        Assert.Equal(1, Occurrences(pane, "read: read,"));

        // Whether an answer can go in is asked before Claude is, and a new draft is written as one.
        Assert.True(pane.IndexOf("ComposeDocument.WhyNoAnswerGoesIn(doc, startsOver: freshDraft)", StringComparison.Ordinal)
            < pane.IndexOf("DraftRound.RunAsync(", StringComparison.Ordinal));
        Assert.Matches(@"round\.StartsOver\s*\? DraftAnswer\.ReadNew\(answer, sent: round\.Draft\.Text, request\)", pane);
    }

    /// <summary>
    /// A request belongs to the draft it was asked for, and so does the conversation with Claude. Both end in all three ways
    /// a draft can go: its window closes, which disposes the pane; a reply in the reading pane closes, which only hides the
    /// pane; and the next reply there gets the same pane again. The live pane test closes a window; the other two are held
    /// here alone.
    /// </summary>
    [Fact]
    public void ARequestEndsWithItsDraft_HoweverTheDraftGoes()
    {
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));

        foreach ((string[] lines, string member, string file, string call) in new[]
        {
            (pane, "partial void DisposeCustomResources(", "TaskPane/AITaskPane.cs", "StopRequest();"),
            (pane, "partial void DisposeCustomResources(", "TaskPane/AITaskPane.cs", "EndSession();"),
            (pane, "public void ResetForNewEmail(", "TaskPane/AITaskPane.cs", "StopRequest();"),
            (pane, "public void ResetForNewEmail(", "TaskPane/AITaskPane.cs", "EndSession();"),
            (pane, "internal bool EndRequestWithItsReply(", "TaskPane/AITaskPane.cs", "StopRequest();"),
            (pane, "internal bool EndRequestWithItsReply(", "TaskPane/AITaskPane.cs", "EndSession();"),
            (pane, "private void EndSession(", "TaskPane/AITaskPane.cs", "_session?.Dispose();"),
            (addIn, "private void EndRequestOf(", "ThisAddIn.cs", "pane.EndRequestWithItsReply()"),
            (addIn, "private void Explorer_InlineResponseClose(", "ThisAddIn.cs", "EndRequestOf(ctrl);"),
            (addIn, "private void Explorer_InlineResponse(", "ThisAddIn.cs", "EndRequestOf(ctrl);"),
        })
        {
            Assert.Contains(call, SourceText.CodeOnly(SourceText.MemberBody(lines, member, "        ", file)), StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// The person is told once, where the reply is: in the window it was opened in, whichever of the two Outlook reports
    /// first, or in the reading pane when a reply is there again. Which one Outlook reports first was not seen.
    /// </summary>
    [Fact]
    public void ARequestThatEndedWithItsReply_IsToldOnce_InThePaneTheReplyIsIn()
    {
        object reading = new object();
        object window = new object();
        TimeSpan At(double seconds) => TimeSpan.FromSeconds(100 + seconds);

        var closedFirst = new RequestLeftBehind();
        Assert.Null(closedFirst.Ended(reading, At(0)));
        Assert.True(closedFirst.OpenedInAWindow(window, At(1)));
        Assert.False(closedFirst.ReplyIsBack(reading));

        var openedFirst = new RequestLeftBehind();
        Assert.False(openedFirst.OpenedInAWindow(window, At(0)));
        Assert.Same(window, openedFirst.Ended(reading, At(1)));
        Assert.False(openedFirst.ReplyIsBack(reading));

        var anotherMail = new RequestLeftBehind();
        Assert.False(anotherMail.OpenedInAWindow(window, At(0)));
        Assert.Null(anotherMail.Ended(reading, At(6)));
        Assert.False(anotherMail.OpenedInAWindow(new object(), At(12)));
        Assert.False(anotherMail.ReplyIsBack(new object()));
        Assert.True(anotherMail.ReplyIsBack(reading));
        Assert.False(anotherMail.ReplyIsBack(reading));

        GC.KeepAlive(window);
    }

    /// <summary>
    /// After a wait, the add-in's code has to be back on Outlook's thread, where a mail may be read and written. Every
    /// handler that waits says so in its first line; further down it does not hold for the handler (<c>UiThread</c>).
    /// </summary>
    [Fact]
    public void EveryHandlerThatWaits_ComesBackToOutlooksThread_FromItsFirstLine()
    {
        int handlers = 0;
        foreach (string name in new[] { "AITaskPane.cs", "SettingsDialog.cs", "SettingsDialog.Prompts.cs" })
        {
            string code = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", name)));
            MatchCollection first = Regex.Matches(code, @"\basync void (\w+)\([^)]*\)\s*\{\s*(\S+)");
            Assert.Equal(Occurrences(code, "async void "), first.Count);
            Assert.All(first, handler => Assert.Equal("UiThread.ComeBackHere();", handler.Groups[2].Value));
            handlers += first.Count;
        }

        Assert.Equal(7, handlers);
        Assert.DoesNotContain(
            Directory.EnumerateFiles(RepoPaths.RepoRoot(), "*.cs").Concat(Directory.EnumerateFiles(Path.Combine(RepoPaths.RepoRoot(), "Services"), "*.cs")),
            file => SourceText.CodeOnly(File.ReadAllText(file)).Contains("async void ", StringComparison.Ordinal));
    }

    /// <summary>
    /// Two main windows can each have a reply open, and the active one is not always the one the pane stands in. So a pane
    /// reads and writes the mail of its own window, and a reply's events reach the pane of the window they came from. No live
    /// test opens a second main window, so this is held here alone.
    /// </summary>
    [Fact]
    public void APaneIsForTheReplyOfItsOwnWindow_NeverOfTheActiveOne()
    {
        string pane = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        Assert.DoesNotContain("ActiveExplorer(", pane, StringComparison.Ordinal);
        Assert.Contains("((dynamic)_owningExplorer).ActiveInlineResponse;", pane, StringComparison.Ordinal);
        Assert.Contains("((dynamic)_owningExplorer).ActiveInlineResponseWordEditor;", pane, StringComparison.Ordinal);

        string addIn = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));
        Assert.DoesNotContain("ActiveExplorer(", addIn, StringComparison.Ordinal);
        Assert.Contains("_opened = item => addIn.Explorer_InlineResponse(explorer, item);", addIn, StringComparison.Ordinal);
        Assert.Contains("_closed = () => addIn.Explorer_InlineResponseClose(explorer);", addIn, StringComparison.Ordinal);
    }

    /// <summary>
    /// A window that was open before the add-in started, because setup was at work or a person switched the add-in on later,
    /// is listened to like one that opens after. Otherwise its pane would stay behind when it closes, and a reply in it would
    /// get none.
    /// </summary>
    [Fact]
    public void AWindowThatIsOpenWhenTheAddInStarts_IsListenedToAsOneThatOpensLater()
    {
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));
        string start = SourceText.CodeOnly(SourceText.MemberBody(addIn, "private void StartUp()", "        ", "ThisAddIn.cs"));

        Assert.Matches(@"_inspectors\.NewInspector \+= Inspectors_NewInspector;[^}]*for \(int i = 1; i <= _inspectors\.Count; i\+\+\)\s*Inspectors_NewInspector\(_inspectors\[i\]\);", start);
        Assert.Matches(@"_explorers\.NewExplorer \+= Explorers_NewExplorer;\s*for \(int i = 1; i <= _explorers\.Count; i\+\+\)\s*Explorers_NewExplorer\(_explorers\[i\]\);", start);

        // Listening to a window is what takes its pane away when it closes. No window is listened to twice.
        string mail = SourceText.CodeOnly(SourceText.MemberBody(addIn, "private void Inspectors_NewInspector(", "        ", "ThisAddIn.cs"));
        Assert.Contains("RemovePaneForWindow(inspector)", mail, StringComparison.Ordinal);
        string main = SourceText.CodeOnly(SourceText.MemberBody(addIn, "private bool HookExplorer(", "        ", "ThisAddIn.cs"));
        Assert.Matches(@"if \(FindHooked\(explorer\) != null\)\s*return false;", main);
        Assert.Contains("RemovePaneForWindow(explorer);", main, StringComparison.Ordinal);
    }

    [Fact]
    public void NoProcessIsStartedAhead_ByARequest_ByTheSettings_OrAsOutlookStarts()
    {
        string service = SourceText.CodeOnly(string.Join("\n", ServiceLines()));
        string addIn = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));

        Assert.DoesNotContain("WarmUp", service, StringComparison.Ordinal);
        Assert.DoesNotContain("_warmProcess", service, StringComparison.Ordinal);
        Assert.DoesNotContain("ClaudeService.WarmUp", addIn, StringComparison.Ordinal);
    }

    private static int Occurrences(string text, string what)
    {
        int count = 0;
        for (int at = text.IndexOf(what, StringComparison.Ordinal); at >= 0; at = text.IndexOf(what, at + what.Length, StringComparison.Ordinal))
        {
            count++;
        }

        return count;
    }
}
