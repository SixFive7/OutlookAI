// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The title of a mail in the pane's requests (<see cref="DraftTitle"/>): an edit is given the title that is there, a new draft
/// never one Claude wrote for the old one, and both get the one Outlook set on a reply or a forward. T2 <c>LivePaneTests</c>
/// does it in Outlook.
/// </summary>
public sealed class DraftTitleTests
{
    private const string OutlooksReply = "RE: Offer 12";

    /// <summary>A mail that opened with a title, and then got those Claude wrote and the one that is there now.</summary>
    private static DraftTitle Read(string opened, string now, params string[] claudes)
    {
        DraftTitleMemory memory = new DraftTitleMemory(opened);
        FakeMail mail = new FakeMail { Subject = opened };
        foreach (string title in claudes)
        {
            _ = memory.Put(mail, memory.Read(mail.Subject), title);
        }

        return memory.Read(now);
    }

    private static string Prompt(DraftTitle title)
    {
        StringBuilder prompt = new StringBuilder();
        title.Append(prompt);
        return prompt.ToString();
    }

    private static DraftVersion Version(DraftTitle? title, string text = "Dear Anna") => new DraftVersion(text, "", "", title: title);

    [Theory]
    [InlineData(OutlooksReply, OutlooksReply, null, DraftTitleBy.Opened)]
    [InlineData(OutlooksReply, OutlooksReply + " ", null, DraftTitleBy.Opened)]
    [InlineData("", "", null, DraftTitleBy.Opened)]
    [InlineData("", "Lunch", "Lunch", DraftTitleBy.Claude)]
    [InlineData("", "Lunch", "Lunch|Lunch on Monday", DraftTitleBy.Claude)]
    [InlineData("", "Lunch on Friday", "Lunch|Lunch on Monday", DraftTitleBy.Person)]
    [InlineData("", "Lunch", null, DraftTitleBy.Person)]
    [InlineData(OutlooksReply, "", null, DraftTitleBy.Person)]
    [InlineData(OutlooksReply, OutlooksReply, "RE: Offer 13", DraftTitleBy.Opened)]
    public void WhoseTitleItIs(string opened, string now, string? claudes, DraftTitleBy by)
    {
        DraftTitle title = Read(opened, now, claudes?.Split('|') ?? Array.Empty<string>());

        Assert.Equal(by, title.By);
        Assert.Equal(now, title.Now);
        Assert.Equal(opened, title.Opened);
    }

    /// <summary>What each button hands Claude: an edit the title that is there, a new draft never one Claude wrote before.</summary>
    [Theory]
    [InlineData(OutlooksReply, OutlooksReply, null, OutlooksReply)]
    [InlineData(OutlooksReply, "RE: Offer 13", "RE: Offer 13", OutlooksReply)]
    [InlineData(OutlooksReply, "Our offer", null, "Our offer")]
    [InlineData("", "Lunch", "Lunch", "")]
    [InlineData("", "Lunch", null, "Lunch")]
    public void AnEditGetsTheTitleThatIsThere_AndANewDraftOnlyOutlooksOrThePersons(string opened, string now, string? claudes, string forANewDraft)
    {
        DraftTitle there = Read(opened, now, claudes?.Split('|') ?? Array.Empty<string>());

        DraftTitle edit = DraftRound.First(Version(there), startsOver: false).Draft.Title!;
        DraftTitle anew = DraftRound.First(Version(there), startsOver: true).Draft.Title!;

        Assert.Equal(now, edit.Now);
        Assert.Equal(forANewDraft, anew.Now);
        Assert.Equal(opened, edit.Opened);
        Assert.Equal(opened, anew.Opened);
        if (forANewDraft != now)
        {
            Assert.DoesNotContain(now, Prompt(anew), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("", "", null, "The email has no title (subject) yet.", "Write one: short, saying what the email is about, in the language of the email.")]
    [InlineData("RE: ", "RE: ", null, "as it was when the user opened it:", "in the language of the email, behind the mark of a reply or a forward that is there.")]
    [InlineData("AW: WG:", "AW: WG:", null, "as it was when the user opened it:", "behind the mark of a reply or a forward that is there.")]
    [InlineData("回复：", "回复：", null, "as it was when the user opened it:", "behind the mark of a reply or a forward that is there.")]
    [InlineData(OutlooksReply, OutlooksReply, null, "as it was when the user opened it:", "Keep it exactly as it is, the mark of a reply or a forward included, unless the request asks for another one.")]
    [InlineData(OutlooksReply, "Our offer", null, "The title it has now, which the user typed:", "The user chose it, so it stays exactly as it is, unless the request asks for another one.")]
    [InlineData("", "Lunch", "Lunch", "The title it has now, which you wrote earlier:", "Leave it when it still says what the email is about")]
    [InlineData(OutlooksReply, "", null, "The user took it out, and the email has no title now.", "Write one: short")]
    public void TheRequestSaysWhoseTheTitleIs_AndWhatToDoWithIt(string opened, string now, string? claudes, string whose, string rule)
    {
        string prompt = Prompt(Read(opened, now, claudes?.Split('|') ?? Array.Empty<string>()));

        Assert.StartsWith("## Title", prompt, StringComparison.Ordinal);
        Assert.Contains(whose, prompt, StringComparison.Ordinal);
        Assert.Contains(rule, prompt, StringComparison.Ordinal);
        Assert.Contains("[[title: ", prompt, StringComparison.Ordinal);
        Assert.Contains("Without it the title stays as it is.", prompt, StringComparison.Ordinal);

        // A title is content, like the draft: each stands between two lines that no title can hold.
        string[] lines = prompt.Split("\r\n");
        foreach (string title in new[] { opened, now }.Where(t => t.Trim().Length > 0))
        {
            int at = Array.IndexOf(lines, title);
            Assert.StartsWith("---CONTENT-", lines[at - 1], StringComparison.Ordinal);
            Assert.Equal(lines[at - 1], lines[at + 1]);
        }
    }

    [Fact]
    public void ThePrompt_HasTheTitleBeforeTheDraft_AndARequestForASelectionHasNone()
    {
        DraftPrompt words = new DraftPrompt(_ => "");
        string edit = words.Edit("Fix it", null, DraftRound.First(Version(Read("", "Lunch")), startsOver: false), first: true);
        Assert.True(edit.IndexOf("## Title", StringComparison.Ordinal) < edit.IndexOf("## Current Draft", StringComparison.Ordinal));
        Assert.Contains("Write the updated draft text only. The line for the title goes in front of it", edit, StringComparison.Ordinal);

        // Said again in a later message too: whose it is can have changed, and the rule with it.
        Assert.Contains("## Title", words.Edit("Shorten", null, DraftRound.First(Version(Read("", "Lunch")), startsOver: false), first: false), StringComparison.Ordinal);

        string selection = words.Edit("Fix it", null, DraftRound.First(new DraftVersion("Dear Anna", "", "", "Anna"), startsOver: false), first: true);
        Assert.DoesNotContain("title", selection, StringComparison.OrdinalIgnoreCase);
    }

    // ===== What an answer does with it =====

    [Theory]
    [InlineData("[[title: Lunch on Monday]]\n\nDear Anna,\nHello", "Dear Anna,\nHello", "Lunch on Monday")]
    [InlineData("Dear Anna,\r\nHello\r\n  [[Title:RE: [JIRA-12] and [x]]]  ", "Dear Anna,\r\nHello\r\n", "RE: [JIRA-12] and [x]")]
    [InlineData("[[subject: Caf\u00E9 \U0001F600\tat 5]]\nHello", "Hello", "Caf\u00E9 \U0001F600 at 5")]
    [InlineData("[[title: One]]\n[[title: Two]]\nHello", "Hello", "One")]
    [InlineData("[[title:  ]]\nHello", "Hello", null)]
    [InlineData("Hello [[title: One]] there", "Hello [[title: One]] there", null)]
    [InlineData("Hello", "Hello", null)]
    public void AnAnswersTitle_IsTakenOutOfItsText(string answer, string text, string? title)
    {
        DraftAnswer read = DraftAnswer.Read(answer, sent: "Hello", request: null);

        Assert.Equal(text, read.Text);
        Assert.Equal(title, read.Title);
        Assert.False(read.IsTitleAlone);
        Assert.Equal(title, DraftAnswer.ReadNew(answer, sent: null, request: null).Title);
    }

    [Fact]
    public void ALineLikeATitlesInTheDraftItself_StaysText_AndATitleThatIsTooLongIsCut()
    {
        DraftAnswer about = DraftAnswer.Read("Write it so:\n[[title: X]]\nBye", sent: "Write it so:\r[[title: X]]\rBy", request: null);
        Assert.Equal("Write it so:\n[[title: X]]\nBye", about.Text);
        Assert.Null(about.Title);

        string endless = DraftAnswer.Read("[[title: " + new string('x', 300) + "]]\nHello", null, null).Title!;
        Assert.Equal(DraftTitle.LongestTitle, endless.Length);
    }

    /// <summary>"Give it a better title" can bring a title and no text: that empties no draft.</summary>
    [Fact]
    public void AnAnswerThatIsATitleAlone_LeavesTheText()
    {
        DraftAnswer read = DraftAnswer.Read("[[title: Lunch]]\n", sent: "Hello", request: "a better title");

        Assert.True(read.IsTitleAlone);
        Assert.Equal("Claude left the text as it was. Claude wrote the title.", read.Done(DraftWriteReport.TextStays, "Claude wrote the title."));
        Assert.False(DraftAnswer.Read("[[title: Lunch]]\n[[remove picture:1]]", "[[picture:1]]", null).IsTitleAlone);
        Assert.False(DraftAnswer.Read("", "Hello", null).IsTitleAlone);
    }

    [Theory]
    // An edit: the answer names one, or the one that is there stays.
    [InlineData(false, "", "", null, "Lunch", "Lunch", "Claude wrote the title.")]
    [InlineData(false, OutlooksReply, OutlooksReply, null, "RE: Offer 13", "RE: Offer 13", "Claude changed the title; it was \"RE: Offer 12\".")]
    [InlineData(false, OutlooksReply, OutlooksReply, null, null, OutlooksReply, null)]
    [InlineData(false, OutlooksReply, OutlooksReply, null, OutlooksReply, OutlooksReply, null)]
    [InlineData(false, "", "Lunch", "Lunch", null, "Lunch", null)]
    [InlineData(false, "", "Lunch", null, null, "Lunch", null)]
    // A new draft: a title of Claude's goes with the draft it was for, and one of the person's stays.
    [InlineData(true, OutlooksReply, "RE: Offer 13", "RE: Offer 13", null, OutlooksReply, "The title is the one the mail opened with again; it was \"RE: Offer 13\".")]
    [InlineData(true, "", "Lunch", "Lunch", null, "", "The title of the old draft is gone; it was \"Lunch\".")]
    [InlineData(true, "", "Lunch", "Lunch", "Dinner", "Dinner", "Claude changed the title; it was \"Lunch\".")]
    [InlineData(true, "", "Lunch", null, null, "Lunch", null)]
    public void TheMailGetsTheTitleTheAnswerNames_ElseTheOneClaudeWasGiven(
        bool startsOver, string opened, string there, string? claudes, string? named, string after, string? said)
    {
        DraftTitleMemory memory = new DraftTitleMemory(opened);
        FakeMail mail = new FakeMail { Subject = opened };
        if (claudes != null)
        {
            _ = memory.Put(mail, memory.Read(mail.Subject), claudes);
        }

        mail.Subject = there;
        DraftTitle given = DraftRound.First(Version(memory.Read(mail.Subject)), startsOver).Draft.Title!;

        Assert.Equal(said, memory.Put(mail, given, named));
        Assert.Equal(after, mail.Subject);
        if (named != null && named != opened)
        {
            Assert.Equal(DraftTitleBy.Claude, memory.Read(mail.Subject).By);
        }
    }

    [Fact]
    public void ATitleOutlookDoesNotTake_IsSaid_AndIsNoFailureOfTheText()
    {
        DraftTitleMemory memory = new DraftTitleMemory("");
        FakeMail mail = new FakeMail { Subject = "", Refuses = new COMException("no", unchecked((int)0x80004005)) };

        Assert.Equal("Outlook did not take the title \"Lunch\" (COMException 0x80004005).", memory.Put(mail, memory.Read(""), "Lunch"));
    }

    // ===== A title typed while Claude works =====

    [Fact]
    public void ATitleTypedWhileClaudeWorks_IsAChange_LikeTypedText()
    {
        DraftTitleMemory memory = new DraftTitleMemory("");
        DraftRound first = DraftRound.First(Version(memory.Read("")), startsOver: false);

        Assert.Null(first.After("answer", Version(memory.Read(" "))));

        DraftRound again = first.After("[[title: Lunch]]\nDear Anna, hello", Version(memory.Read("Lunch on Friday")))!;
        DraftChange change = Assert.Single(again.Changes);
        Assert.True(change.InTitle);
        Assert.Equal("Lunch on Friday", change.Now);

        string prompt = new DraftPrompt(_ => "").Edit("Fix it", null, again, first: false);
        Assert.Contains("The title it has now, which the user typed:", prompt, StringComparison.Ordinal);
        Assert.Contains("Added in the title:", prompt, StringComparison.Ordinal);
    }

    [Fact]
    public void ANewDraft_IsAskedForAgain_WhenThePersonTypesATitle_AndNotForTheOneClaudeWroteBefore()
    {
        DraftTitleMemory memory = new DraftTitleMemory(OutlooksReply);
        FakeMail mail = new FakeMail { Subject = OutlooksReply };
        _ = memory.Put(mail, memory.Read(mail.Subject), "RE: Offer 13");
        DraftRound first = DraftRound.First(Version(memory.Read(mail.Subject)), startsOver: true);

        // The old draft's title stands there until the answer goes in, and going back to Outlook's changes nothing either.
        Assert.Null(first.After("answer", Version(memory.Read("RE: Offer 13"))));
        Assert.Null(first.After("answer", Version(memory.Read(OutlooksReply))));

        DraftRound again = first.After("answer", Version(memory.Read("Our offer")))!;
        Assert.Equal(DraftTitleBy.Person, again.Draft.Title!.By);
        DraftChange change = Assert.Single(again.Changes);
        Assert.Equal((OutlooksReply, "Our offer"), (change.Was, change.Now));
    }

    // ===== The thread of a mail that gets another title =====

    private const string FirstIndex = "01DA00000000000102030405060708090A0B0C0D0E0F";

    [Theory]
    [InlineData(FirstIndex + "8000000000", true)]
    [InlineData(FirstIndex + "80000000008000000001", true)]
    [InlineData(FirstIndex, false)]
    [InlineData("", false)]
    public void AReplyStaysInItsThread_AndANewMailKeepsNothingOfItsEarlierTitle(string index, bool answers)
    {
        FakeMail mail = new FakeMail { Subject = "Offer 12" };
        mail.ConversationIndex = index;

        MailTitle.Set(mail, "Offer 13");

        Assert.Equal("Offer 13", mail.Subject);
        Assert.Equal(answers ? "Offer 12" : "Offer 13", mail.ConversationTopic);
        Assert.Equal(answers ? index : FakeMail.IndexOfAnotherThread, mail.ConversationIndex);
    }

    /// <summary>A signature that is fixed for replies alone, or for new mail alone, is asked for by it.</summary>
    [Theory]
    [InlineData(FirstIndex + "8000000000", true)]
    [InlineData(FirstIndex, false)]
    [InlineData("", null)]
    [InlineData(null, null)]
    [InlineData("no hexadecimal", null)]
    public void WhetherADraftAnswersAnotherMail(string? index, bool? answers)
    {
        Assert.Equal(answers, MailTitle.AnswersAnother(index));
    }

    /// <summary>The server's word whether the thread was kept (<c>conversationTopicPreserved</c>).</summary>
    [Theory]
    [InlineData(FirstIndex + "8000000000", "Offer", false, false, true)]
    [InlineData(FirstIndex + "8000000000", "Offer", false, true, false)]
    [InlineData(FirstIndex + "8000000000", null, false, false, false)]
    [InlineData(FirstIndex, "Offer", false, false, null)]
    [InlineData(null, "Offer", false, false, null)]
    [InlineData(FirstIndex, "Offer", true, false, true)]
    [InlineData(null, "Offer", true, false, false)]
    public void WhetherTheThreadWasKept(string? index, string? topic, bool answers, bool refuses, bool? kept)
    {
        FakeMail mail = new FakeMail { Subject = "Offer", RefusesProperties = refuses };

        Assert.Equal(kept, MailTitle.Set(mail, "Another", topic, index, answers));
        Assert.Equal("Another", mail.Subject);
    }
}
