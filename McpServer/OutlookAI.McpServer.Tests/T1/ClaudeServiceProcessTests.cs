// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// 224 (a), decided 2026-11-30: the add-in starts a Claude Code process for a request, and for nothing else. Until
/// then every request started one more, ahead of the next, and a change of model in the settings did too (Q182 (a)
/// had already taken the one at Outlook's start). Given no prompt, Claude Code sent the bare "-" to the model a few
/// seconds later and exited - a model request for nothing, after 221 of the add-in's 227 actions measured on
/// 2026-12-15. Since 2026-12-28 the one of a draft stays for the next request about that draft, and asks the model
/// nothing meanwhile. The add-in is built only on the maintainer's workstation, so this reads its source, as
/// <see cref="TaskPaneSignatureChoiceTests"/> does; T2 <c>LivePaneTests</c> drives the pane, and counts the Claude
/// Code processes.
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

        // Two ways: a request about a draft, in the draft's own conversation, and the choice of a signature, by itself.
        // Core's ClaudeRunning is the only class the build lets start it, and it does so at the first request.
        Assert.DoesNotContain("Process.Start(", code, StringComparison.Ordinal);
        Assert.Equal(1, Occurrences(code, "ClaudeConversation.AskOnce("));
        Assert.Equal(1, Occurrences(code, "session.Ask("));
        string choice = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static async Task<string> SelectSignatureAsync(", "        ", ServicePath));
        Assert.Contains("ClaudeConversation.AskOnce(ClaudePath, ClaudeWorkFolder.Prepare(), ModelToSend,", choice, StringComparison.Ordinal);
        string session = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static DraftSession NewSession(", "        ", ServicePath));
        Assert.Contains("new DraftSession(ClaudePath, ClaudeWorkFolder.Prepare, PictureDrawing.Draw)", session, StringComparison.Ordinal);
    }

    /// <summary>
    /// "Draft new email" gives Claude no picture and no attachment, and so does every request while the person has the
    /// switch off. The same is asked for every round of a request, and once: a switch that is turned meanwhile changes
    /// nothing about it.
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

        // And what is read ahead of a request is asked for by one with files alone.
        Assert.Equal(1, Occurrences(pane, ".ReadFilesAhead("));
        Assert.True(pane.IndexOf("if (first == null)", StringComparison.Ordinal) < pane.IndexOf(".ReadFilesAhead(", StringComparison.Ordinal));
    }

    /// <summary>
    /// "Draft new email" starts over: the maintainer's words of 2026-12-26 are that what is in the draft "would poison
    /// the context". So neither the draft nor the earlier turns go into its request, and a draft that holds something is
    /// asked about before anything is cleared. What of the draft a request is given is <see cref="DraftRoundTests"/>' to
    /// hold; this holds that the pane takes it from there and from nowhere else.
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
    /// Question 264: every call of an edit goes through <c>DraftRound.RunAsync</c>, which puts an answer in only when the
    /// draft is still the one it was made for, and every later call is told what changed since the one before.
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

        // Whether an answer can go in at all is asked before the AI is, and a new draft is written as one.
        Assert.True(pane.IndexOf("ComposeDocument.WhyNoAnswerGoesIn(doc, startsOver: freshDraft)", StringComparison.Ordinal)
            < pane.IndexOf("DraftRound.RunAsync(", StringComparison.Ordinal));
        Assert.Matches(@"round\.StartsOver\s*\? DraftAnswer\.ReadNew\(answer, sent: round\.Draft\.Text, request\)", pane);
    }

    /// <summary>
    /// A request belongs to the draft it was asked for, and so does the conversation with Claude. Its window closing
    /// disposes the pane, a reply in the reading pane that closes only hides it, and the next such reply gets the same pane
    /// again: each ends both. The live pane test closes a window; the two in the reading pane are held here alone.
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
    /// And the person is told, once, where the reply is: in the window it was popped out into, whichever of the two Outlook
    /// reports first, else in the reading pane when a reply is there again. The order Outlook really keeps was not seen.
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
    /// What goes on after a wait goes on on Outlook's thread, where a mail may be read and written: every handler of the
    /// add-in that waits says so in its first line. Further down it does not hold for the handler (<c>UiThread</c>).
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
    /// Two main windows can each have a reply open, and the active one is not always the one the pane stands in: a pane
    /// reads and writes the mail of its own window, and a reply's events reach the pane of the window they came from.
    /// Until 2026-12-28 both asked for the active window. Not driven in Outlook: no live test opens a second main window.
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
    /// A window that was open before the add-in started - setup was at work, or a person switched the add-in on later - is
    /// listened to as one opened after. Until 2026-12-29 only the main window in front was: the pane of a mail window
    /// opened before stayed behind when that window closed, and a reply in a second main window got none.
    /// </summary>
    [Fact]
    public void AWindowThatIsOpenWhenTheAddInStarts_IsListenedToAsOneThatOpensLater()
    {
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));
        string start = SourceText.CodeOnly(SourceText.MemberBody(addIn, "private void StartUp()", "        ", "ThisAddIn.cs"));

        Assert.Matches(@"_inspectors\.NewInspector \+= Inspectors_NewInspector;[^}]*for \(int i = 1; i <= _inspectors\.Count; i\+\+\)\s*Inspectors_NewInspector\(_inspectors\[i\]\);", start);
        Assert.Matches(@"_explorers\.NewExplorer \+= Explorers_NewExplorer;\s*for \(int i = 1; i <= _explorers\.Count; i\+\+\)\s*Explorers_NewExplorer\(_explorers\[i\]\);", start);

        // Listening to a window is what takes its pane away when it closes, and one window is never listened to twice.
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
