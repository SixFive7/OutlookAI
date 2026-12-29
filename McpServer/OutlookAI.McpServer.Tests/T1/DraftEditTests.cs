using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a draft's edit is kept without a window and without a page of Outlook's: the open mail is changed and put back
/// before the close, and the saved draft is read again (<see cref="DraftEdit"/>). The stand-ins answer as Outlook was
/// measured to (<c>T2/LiveDraftOnTheWireTests</c>, 2026-12-28); that a draft made this way leaves as normal mail is the
/// live tier's to show (<c>T2/LiveDraftsLeaveAsNormalMailTests</c>).
/// </summary>
public sealed class DraftEditTests
{
    private const int RefusedByOutlook = unchecked((int)0x80004005);

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void MarkChanged_ChangesTheOpenMail_AndLeavesItAsItWas(int importance)
    {
        StandInMail mail = new(importance);

        Assert.Null(DraftEdit.MarkChanged(new StandInInspector { CurrentItem = mail }));

        Assert.Equal(importance, mail.Importance);
        Assert.Equal(2, mail.Written.Count);
        Assert.NotEqual(importance, mail.Written[0]);
        Assert.Equal(importance, mail.Written[1]);
    }

    [Fact]
    public void MarkChanged_SaysWhy_WhenThereIsNoMailOrItsImportanceDidNotComeBack()
    {
        Assert.Equal("NoCurrentItem", DraftEdit.MarkChanged(new StandInInspector()));
        Assert.Equal("ImportanceNotRestored", DraftEdit.MarkChanged(new StandInInspector { CurrentItem = new StandInMail(1) { KeepsTheFirstValueWritten = true } }));
    }

    [Theory]
    [InlineData("", "Beste lezer,\r", "", "Beste lezer,\r\n", true)]
    [InlineData("", "Beste lezer,\r", "", "", false)]
    [InlineData("oud\r", "nieuw\r", "oud\r\n", "oud \r\n\r\n", false)]
    [InlineData("oud\r", "nieuw\r", "oud\r\n", "nieuw\r\n", true)]
    [InlineData("zelfde\r", "zelfde\r", "zelfde\r\n", "zelfde\r\n", true)]
    [InlineData("a\r", "a\u0001/\uFFFC\r", "a", "a", true)]
    [InlineData(null, "a", null, null, false)]
    public void WasKept_IsFalse_OnlyWhenWordsTextChangedAndTheSavedDraftsDidNot(string? wordBefore, string? wordAfter, string? storedBefore, string? storedAfter, bool kept)
    {
        Assert.Equal(kept, DraftEdit.WasKept(wordBefore, wordAfter, storedBefore, storedAfter));
    }

    [Fact]
    public void TheDirectRead_AddsNoPageAndActivatesNothing()
    {
        object editor = new();
        StandInInspector inspector = new() { Editor = editor };

        Assert.Same(editor, ComposeSurface.ReadEditorDirectly(inspector, out string? error));

        Assert.Null(error);
        Assert.Equal(0, inspector.Activations);
        Assert.Equal(0, inspector.PagesAsked);
    }

    [Fact]
    public void ARefusedDirectRead_IsFollowedByThePromotionOfTheSameDraft()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);

        // This Outlook was promoted before, so the draft's editor is read directly - and refused, until its window is activated.
        registry.Update(
            state =>
            {
                SessionRegistryRules.EditorOutcome(state, outlook, DraftEditorRoute.Promote, editorObtained: true, 5);
                return 0;
            },
            out _);
        object editor = new();
        StandInInspector inspector = new() { Editor = editor, RefusesUntilActivated = true };
        DraftEditorGate gate = new(registry, outlook);

        object? document = ComposeSurface.ObtainWordEditor(inspector, gate, out DraftEditorRoute route, out _, out string? error);

        Assert.Same(editor, document);
        Assert.Null(error);
        Assert.Equal(1, inspector.Activations);
        Assert.Equal(0, inspector.PagesAsked);

        // The route decides the commit, so it is the one that gave the editor; and the next draft reads directly again.
        Assert.Equal(DraftEditorRoute.Promote, route);
        Assert.Equal(DraftEditorRoute.Promote, gate.LastRoute);
        Assert.Equal(DraftEditorRoute.Direct, NextRoute(registry, outlook));
    }

    [Fact]
    public void AnEditorRefusedOnBothRoutes_IsAnErrorThatNamesOutlooksAnswer()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);
        StandInInspector inspector = new() { RefusesUntilActivated = true, RefusesAlways = true };

        Assert.Null(ComposeSurface.ObtainWordEditor(inspector, new DraftEditorGate(registry, outlook), out _, out _, out string? error));

        Assert.StartsWith(ComErrorTokens.NoWordEditor, error, StringComparison.Ordinal);
        Assert.Contains("0x80004005", error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void AnEditThatDidNotHold_SendsTheNextDraftThroughThePromotion()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);
        registry.Update(
            state =>
            {
                SessionRegistryRules.EditorOutcome(state, outlook, DraftEditorRoute.Promote, editorObtained: true, 5);
                return 0;
            },
            out _);
        Assert.Equal(DraftEditorRoute.Direct, NextRoute(registry, outlook));

        ComposeSurface.DirectEditNotKept(new DraftEditorGate(registry, outlook));

        Assert.Equal(DraftEditorRoute.Promote, NextRoute(registry, outlook));
    }

    /// <summary>
    /// Outlook's "Message" page stays in a saved draft as a custom form, and such a mail leaves Outlook as plain text with a
    /// winmail.dat (72 of 72, 2026-12-28). So no program of OutlookAI's names the pages, whatever for.
    /// </summary>
    [Fact]
    public void NoProductCode_NamesOutlooksFormPages()
    {
        string root = RepoPaths.RepoRoot();
        string[] places =
        {
            "McpServer/OutlookAI.Core", "McpServer/OutlookAI.McpServer", "McpServer/OutlookAI.ComHost", "McpServer/OutlookAI.RemediationTools",
            "McpServer/OutlookAI.RuntimeSetup", "TaskPane", "Services", "Properties",
        };
        List<string> files = Directory.EnumerateFiles(root, "*.cs", SearchOption.TopDirectoryOnly).ToList();
        foreach (string place in places)
        {
            string folder = Path.Combine(root, place.Replace('/', Path.DirectorySeparatorChar));
            Assert.True(Directory.Exists(folder), place + " is not where this test looks - it has stopped proving anything");
            files.AddRange(Directory.EnumerateFiles(folder, "*.cs", SearchOption.AllDirectories).Where(IsSource));
        }

        Assert.True(files.Count > 150, "only " + files.Count + " source files were found - this test has stopped proving anything");
        List<string> found = new();
        foreach (string file in files)
        {
            string[] lines = SourceText.Lines(File.ReadAllText(file));
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i].Contains("ModifiedFormPages", StringComparison.Ordinal) && !lines[i].TrimStart().StartsWith("//", StringComparison.Ordinal))
                {
                    found.Add(Path.GetRelativePath(root, file) + " line " + (i + 1));
                }
            }
        }

        Assert.Empty(found);
    }

    private static bool IsSource(string path)
    {
        char s = Path.DirectorySeparatorChar;
        return !path.Contains(s + "obj" + s, StringComparison.Ordinal) && !path.Contains(s + "bin" + s, StringComparison.Ordinal);
    }

    private static DraftEditorRoute NextRoute(OutlookSessionRegistry registry, ProcessStamp outlook)
    {
        return registry.Update(state => SessionRegistryRules.DecideEditorRoute(false, state.Find(outlook)), out _);
    }

    /// <summary>A draft's inspector, answering as Outlook does; public, because the product reads it late-bound.</summary>
    public sealed class StandInInspector
    {
        /// <summary>The mail in the window.</summary>
        public object? CurrentItem { get; init; }

        /// <summary>Word's document, once Outlook gives it.</summary>
        public object? Editor { get; init; }

        /// <summary>As a window-less Outlook does that has not loaded Word.</summary>
        public bool RefusesUntilActivated { get; init; }

        /// <summary>Whatever is done.</summary>
        public bool RefusesAlways { get; init; }

        /// <summary>How often the window was activated.</summary>
        public int Activations { get; private set; }

        /// <summary>How often a page was asked for.</summary>
        public int PagesAsked { get; private set; }

        /// <summary>The editor, or Outlook's refusal.</summary>
        public object? WordEditor => RefusesAlways || (RefusesUntilActivated && Activations == 0)
            ? throw new COMException("The operation failed.", RefusedByOutlook)
            : Editor;

        /// <summary>Outlook's form pages: nothing of the product's may ask for them.</summary>
        public object? ModifiedFormPages
        {
            get
            {
                PagesAsked++;
                return null;
            }
        }

        /// <summary>Activates the window.</summary>
        public void Activate() => Activations++;
    }

    /// <summary>The mail in a draft's window; public, because the product writes it late-bound.</summary>
    public sealed class StandInMail
    {
        private int _importance;

        /// <param name="importance">What the draft holds.</param>
        public StandInMail(int importance) => _importance = importance;

        /// <summary>Whether every value after the first is taken without effect.</summary>
        public bool KeepsTheFirstValueWritten { get; init; }

        /// <summary>Every value written, in order.</summary>
        public List<int> Written { get; } = new();

        /// <summary>The mail's importance.</summary>
        public int Importance
        {
            get => _importance;
            set
            {
                Written.Add(value);
                if (!KeepsTheFirstValueWritten || Written.Count == 1)
                {
                    _importance = value;
                }
            }
        }
    }
}
