// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where <c>update_draft</c> finds a draft the person has open (<see cref="OpenDraftWindow"/>): in a window of its own, or, a
/// reply written in the reading pane, in one of Outlook's main windows.
/// </summary>
public sealed class OpenDraftWindowTests
{
    private static readonly IntPtr OnTheScreen = StandInOutlook.OnTheScreen;

    private static object? MailIn(StandInOutlook outlook, StandInMail draft, out IntPtr window, out object? mainWindow)
    {
        object? mail = OpenDraftWindow.MailIn(outlook, draft, shown => shown == OnTheScreen, out window, out mainWindow, out string? notRead);
        Assert.Null(notRead);
        return mail;
    }

    [Fact]
    public void AReplyInTheReadingPane_IsFoundInTheMainWindow_ThatHasIt()
    {
        StandInMail reply = new("A1");
        object editor = new();
        StandInWindow main = new(OnTheScreen) { ActiveInlineResponse = reply, ActiveInlineResponseWordEditor = editor };
        StandInOutlook outlook = new();
        outlook.Explorers.All.AddRange(new[] { new StandInWindow(OnTheScreen), new StandInWindow(StandInOutlook.Hidden) { ActiveInlineResponse = reply }, main });
        outlook.Inspectors.All.Add(new StandInWindow(OnTheScreen) { CurrentItem = new StandInMail("B2") });

        Assert.Same(reply, MailIn(outlook, new StandInMail("a1"), out IntPtr window, out object? mainWindow));

        Assert.Equal(OnTheScreen, window);
        Assert.Same(main, mainWindow);
        object there = OpenDraftWindow.InReadingPane(main, "A1");
        Assert.Same(editor, ComposeSurface.ReadEditorDirectly(there, out string? error));
        Assert.Null(error);
        Assert.Null(DraftEdit.MarkChanged(there));
        Assert.Null(DraftEdit.Save(there));
        Assert.Equal((1, 1), (reply.Importance, reply.Saves));
    }

    /// <summary>
    /// The main window gives whatever reply stands in its pane at that moment, and the user can go to another one while the draft
    /// is changed: before its text is asked for, or just after.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AReadingPaneThatShowsAnotherReplyByNow_GivesNothingOfIt(bool whileItsTextIsAskedFor)
    {
        StandInMail reply = new("A1");
        StandInMail another = new("B2");
        StandInWindow main = new(OnTheScreen) { ActiveInlineResponse = reply, ActiveInlineResponseWordEditor = new object() };
        object there = OpenDraftWindow.InReadingPane(main, "A1");
        if (whileItsTextIsAskedFor)
        {
            main.Meanwhile = () => main.ActiveInlineResponse = another;
        }
        else
        {
            main.ActiveInlineResponse = another;
        }

        Assert.Null(ComposeSurface.ReadEditorDirectly(there, out _));
        Assert.NotNull(DraftEdit.MarkChanged(there));
        Assert.NotNull(DraftEdit.Save(there));
        Assert.Equal((1, 0, 1, 0), (reply.Importance, reply.Saves, another.Importance, another.Saves));
    }

    [Fact]
    public void ADraftInAWindowOfItsOwn_IsFoundThere_AndHasNoMainWindow()
    {
        StandInMail draft = new("A1");
        StandInOutlook outlook = new();
        outlook.Explorers.All.Add(new StandInWindow(OnTheScreen) { ActiveInlineResponse = new StandInMail("B2") });
        outlook.Inspectors.All.Add(new StandInWindow(OnTheScreen) { CurrentItem = draft });

        Assert.Same(draft, MailIn(outlook, new StandInMail("A1"), out IntPtr window, out object? mainWindow));

        Assert.Equal(OnTheScreen, window);
        Assert.Null(mainWindow);
    }

    /// <summary>A hidden window is a draft some OutlookAI writes, and a draft without an id was never saved, so nobody can name it.</summary>
    [Fact]
    public void ADraftThatNoWindowOnTheScreenShows_IsNotOpen()
    {
        StandInOutlook outlook = new();
        outlook.Explorers.All.Add(new StandInWindow(OnTheScreen));
        outlook.Explorers.All.Add(new StandInWindow(OnTheScreen) { ActiveInlineResponse = new StandInMail(null) });
        outlook.Inspectors.All.Add(new StandInWindow(StandInOutlook.Hidden) { CurrentItem = new StandInMail("A1") });

        foreach (string? id in new[] { "A1", null })
        {
            Assert.Null(MailIn(outlook, new StandInMail(id), out IntPtr window, out object? mainWindow));
            Assert.Equal((IntPtr.Zero, null), (window, mainWindow));
        }
    }

    /// <summary>
    /// A window with a message of Outlook's in front of it does not say what it holds. That is told, unless another window has the
    /// draft; and a window that holds something without an id holds no draft that has one.
    /// </summary>
    [Fact]
    public void AWindowThatGivesNoAnswer_IsTold_UnlessAnotherOneHasTheDraft()
    {
        string? NotRead(params StandInWindow[] windows)
        {
            StandInOutlook outlook = new();
            outlook.Inspectors.All.AddRange(windows);
            _ = OpenDraftWindow.MailIn(outlook, new StandInMail("A1"), _ => true, out _, out _, out string? notRead);
            return notRead;
        }

        StandInWindow silent = new(OnTheScreen) { GivesNoAnswer = true };
        Assert.Equal("COMException 0x80004005", NotRead(silent));
        Assert.Equal("COMException 0x80004005", NotRead(new StandInWindow(OnTheScreen) { CurrentItem = new StandInMail("B2") }, silent));
        Assert.Null(NotRead(silent, new StandInWindow(OnTheScreen) { CurrentItem = new StandInMail("A1") }));
        Assert.Null(NotRead(new StandInWindow(OnTheScreen) { CurrentItem = new object() }));
        Assert.Null(NotRead());
    }

    /// <summary>
    /// A window that has the draft and gives no handle may be one the person is writing in, and a draft that gives no id can be in
    /// any of them. Neither is a draft that nobody has open.
    /// </summary>
    [Fact]
    public void AWindowWithTheDraftThatGivesNoHandle_AndADraftThatGivesNoId_AreTold()
    {
        StandInOutlook outlook = new();
        outlook.Inspectors.All.Add(new StandInWindow(IntPtr.Zero) { CurrentItem = new StandInMail("A1") });

        Assert.Null(OpenDraftWindow.MailIn(outlook, new StandInMail("A1"), shown => shown == OnTheScreen, out IntPtr window, out _, out string? notRead));
        Assert.Equal((IntPtr.Zero, "it has this draft, and gave no window handle"), (window, notRead));

        Assert.Null(OpenDraftWindow.MailIn(outlook, new StandInMail("A1") { RefusesItsId = true }, _ => true, out _, out _, out notRead));
        Assert.Equal("the draft gave no id", notRead);

        // One that has no id was never saved, so nobody can have named it.
        Assert.Null(OpenDraftWindow.MailIn(outlook, new StandInMail(null), _ => true, out _, out _, out notRead));
        Assert.Null(notRead);
    }

    /// <summary>
    /// What a person typed there Outlook calls unsaved; what a program wrote in the text it does not, so the words are compared
    /// too. A picture that Outlook named anew is no change, and an Outlook that does not say counts as one.
    /// </summary>
    [Fact]
    public void AWindowThatHoldsWhatIsNotSaved_IsTold()
    {
        FakeOutlookItem Mail(
            string body = "See you Friday.", string subject = "The plan", string to = "ann@example.com", string file = "plan.pdf",
            string picture = "image001.png", bool saved = true) => new()
        {
            Saved = saved,
            Subject = subject,
            Body = body,
            Recipients = FakeOutlookList.Of(new FakeOutlookRecipient("Ann", to)),
            Attachments = FakeOutlookList.Of(new FakeOutlookAttachment(file, new byte[4]), new FakeOutlookAttachment(picture, new byte[2])),
        };

        FakeOutlookItem stored = Mail();
        Assert.False(OpenDraftWindow.HoldsUnsaved(stored, Mail()));
        Assert.False(OpenDraftWindow.HoldsUnsaved(stored, Mail(body: "See you\r\n Friday.")));
        Assert.False(OpenDraftWindow.HoldsUnsaved(stored, Mail(picture: "image002.png")));

        foreach (FakeOutlookItem changed in new[]
        {
            Mail(body: "See you Monday."), Mail(subject: "Plans"), Mail(to: "bob@example.com"), Mail(file: "other.pdf"), Mail(saved: false),
        })
        {
            Assert.True(OpenDraftWindow.HoldsUnsaved(stored, changed));
        }

        Assert.True(OpenDraftWindow.HoldsUnsaved(stored, new StandInMail("A1")));
    }

    /// <summary>Saved as a change of the person's own, and with the importance it had.</summary>
    [Fact]
    public void AWindowsMail_IsSaved_OrSaysWhyNot()
    {
        StandInMail mail = new("A1") { Importance = 2 };

        Assert.Null(OpenDraftWindow.Save(mail));
        Assert.Equal((2, 1), (mail.Importance, mail.Saves));

        mail.Refuses = true;
        Assert.Equal("COMException 0x80004005", OpenDraftWindow.Save(mail));
    }

    /// <summary>Public, because the product binds it late.</summary>
    public sealed class StandInMail
    {
        private readonly string? _entryId;

        public StandInMail(string? entryId)
        {
            _entryId = entryId;
        }

        public string? EntryID => RefusesItsId ? throw FakeOutlookItem.Refusal() : _entryId;

        internal bool RefusesItsId { get; init; }

        public int Importance { get; set; } = 1;

        internal int Saves { get; private set; }

        internal bool Refuses { get; set; }

        public void Save() => Saves += Refuses ? throw new COMException("refused", unchecked((int)0x80004005)) : 1;
    }
}
