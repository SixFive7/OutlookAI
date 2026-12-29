using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where <c>update_draft</c> finds a draft the person has open (<see cref="OpenDraftWindow"/>): in a window of its own, or, a
/// reply written in the reading pane, in one of Outlook's main windows.
/// </summary>
public sealed class OpenDraftWindowTests
{
    private static readonly IntPtr OnTheScreen = GetDesktopWindow();

    [Fact]
    public void AReplyInTheReadingPane_IsFoundInTheMainWindow_ThatHasIt()
    {
        StandInMail reply = new("A1");
        object editor = new();
        StandInWindow main = new(OnTheScreen) { ActiveInlineResponse = reply, ActiveInlineResponseWordEditor = editor };
        StandInOutlook outlook = new();
        outlook.Explorers.All.AddRange(new[] { new StandInWindow(OnTheScreen), new StandInWindow(IntPtr.Zero) { ActiveInlineResponse = reply }, main });
        outlook.Inspectors.All.Add(new StandInWindow(OnTheScreen) { CurrentItem = new StandInMail("B2") });

        Assert.Same(reply, OpenDraftWindow.MailIn(outlook, new StandInMail("a1"), out IntPtr window, out object? mainWindow));

        Assert.Equal(OnTheScreen, window);
        Assert.Same(main, mainWindow);
        object there = OpenDraftWindow.InReadingPane(main);
        Assert.Same(editor, ComposeSurface.ReadEditorDirectly(there, out string? error));
        Assert.Null(error);
        Assert.Null(DraftEdit.MarkChanged(there));
        Assert.Null(DraftEdit.Save(there));
        Assert.Equal((1, 1), (reply.Importance, reply.Saves));
    }

    [Fact]
    public void ADraftInAWindowOfItsOwn_IsFoundThere_AndHasNoMainWindow()
    {
        StandInMail draft = new("A1");
        StandInOutlook outlook = new();
        outlook.Explorers.All.Add(new StandInWindow(OnTheScreen) { ActiveInlineResponse = new StandInMail("B2") });
        outlook.Inspectors.All.Add(new StandInWindow(OnTheScreen) { CurrentItem = draft });

        Assert.Same(draft, OpenDraftWindow.MailIn(outlook, new StandInMail("A1"), out IntPtr window, out object? mainWindow));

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
        outlook.Inspectors.All.Add(new StandInWindow(IntPtr.Zero) { CurrentItem = new StandInMail("A1") });

        foreach (string? id in new[] { "A1", null })
        {
            Assert.Null(OpenDraftWindow.MailIn(outlook, new StandInMail(id), out IntPtr window, out object? mainWindow));
            Assert.Equal((IntPtr.Zero, null), (window, mainWindow));
        }
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetDesktopWindow();

    // Public: the product binds them dynamically.

    public sealed class StandInOutlook
    {
        public StandInWindows Explorers { get; } = new();

        public StandInWindows Inspectors { get; } = new();
    }

    public sealed class StandInWindows
    {
        internal List<StandInWindow> All { get; } = new();

        public int Count => All.Count;

        public object Item(int index) => All[index - 1];
    }

    public sealed class StandInWindow : NativeWindows.IOleWindow
    {
        private readonly IntPtr _handle;

        public StandInWindow(IntPtr handle)
        {
            _handle = handle;
        }

        public object? CurrentItem { get; set; }

        public object? ActiveInlineResponse { get; set; }

        public object? ActiveInlineResponseWordEditor { get; set; }

        public int GetWindow(out IntPtr phwnd)
        {
            phwnd = _handle;
            return 0;
        }

        public int ContextSensitiveHelp(bool enterMode) => 0;
    }

    public sealed class StandInMail
    {
        public StandInMail(string? entryId)
        {
            EntryID = entryId;
        }

        public string? EntryID { get; }

        public int Importance { get; set; } = 1;

        internal int Saves { get; private set; }

        public void Save() => Saves++;
    }
}
