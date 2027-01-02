// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a draft's edit is kept without a window and without a page of Outlook's in the draft: the open mail is changed and
/// put back before the close, and the saved draft is read again (<see cref="DraftEdit"/>). And how Outlook comes to load Word
/// with nothing shown (<see cref="ComposeSurface.LoadWordUnseen"/>). The stand-ins answer as Outlook does
/// (<c>T2/LiveDraftOnTheWireTests</c>); <c>T2/LiveDraftsLeaveAsNormalMailTests</c> shows that a draft made this way leaves as
/// normal mail.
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
        Assert.Equal(
            "ImportanceNotRestored: when the user has this draft open, its importance there has to be set back to normal",
            DraftEdit.MarkChanged(new StandInInspector { CurrentItem = new StandInMail(1) { KeepsTheFirstValueWritten = true } }));
    }

    /// <summary>The person can have the draft open, and an importance that nobody chose would stay there.</summary>
    [Theory]
    [InlineData(0, 1, null)]
    [InlineData(2, 1, null)]
    [InlineData(2, 2, "set back to high")]
    [InlineData(0, 2, "set back to low")]
    public void AnImportanceThatOutlookDoesNotTakeBackAtOnce_IsSetAgain(int importance, int refusals, string? said)
    {
        StandInMail mail = new(importance) { RefusesToTakeBack = refusals };

        string? error = DraftEdit.MarkMailChanged(mail);

        if (said == null)
        {
            Assert.Null(error);
            Assert.Equal(importance, mail.Importance);
        }
        else
        {
            Assert.EndsWith(said, error, StringComparison.Ordinal);
        }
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
        Assert.Empty(inspector.Pages);
    }

    [Fact]
    public void Save_SavesTheMailInTheWindow()
    {
        StandInMail mail = new(1);

        Assert.Null(DraftEdit.Save(new StandInInspector { CurrentItem = mail }));

        Assert.Equal(1, mail.Saves);
        Assert.Equal("NoCurrentItem", DraftEdit.Save(new StandInInspector()));
    }

    /// <summary>
    /// The page is on the first draft for as long as that takes and is never saved with it: a mail that has it leaves
    /// Outlook with a winmail.dat. The drafts after it, and the same one opened again, are read without it.
    /// </summary>
    [Fact]
    public void InAnOutlookWithNoWindow_WordIsLoadedOnce_ByThePageOnADraftThatIsClosedUnsaved()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);
        DraftEditorGate gate = new(registry, outlook);
        StandInInspector first = new() { Editor = new object(), RefusesUntilLoaded = true };
        int opened = 0;
        object? Open()
        {
            opened++;
            return new StandInDraft { GetInspector = first };
        }

        Assert.True(ComposeSurface.LoadWordUnseen(gate, Open));

        Assert.Equal(new[] { "Message" }, first.Pages);
        Assert.Equal(new[] { ComposeSurface.OlDiscard }, first.Closes);
        Assert.Equal(0, first.Activations);
        Assert.Equal(DraftEditorRoute.Direct, NextRoute(registry, outlook));

        Assert.False(ComposeSurface.LoadWordUnseen(gate, Open));
        Assert.False(ComposeSurface.LoadWordUnseen(new DraftEditorGate(registry, null), Open));
        Assert.Equal(1, opened);
    }

    /// <summary>Without an editor nothing is recorded, so the draft's own window is activated.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void APageThatGivesNoEditor_LeavesThePromotion(bool opens)
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);
        StandInInspector refuses = new() { RefusesAlways = true };

        Assert.True(ComposeSurface.LoadWordUnseen(
            new DraftEditorGate(registry, outlook),
            () => opens ? new StandInDraft { GetInspector = refuses } : throw new COMException("gone", RefusedByOutlook)));

        Assert.Equal(opens ? new[] { ComposeSurface.OlDiscard } : Array.Empty<int>(), refuses.Closes);
        Assert.Equal(DraftEditorRoute.Promote, NextRoute(registry, outlook));
    }

    /// <summary>A direct read that Outlook refused, or did not keep, is for the promotion: the page would only lead to the next direct read.</summary>
    [Fact]
    public void AfterARefusedDirectRead_ThePageIsNotTriedAgain()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        DraftEditorGate gate = new(temp.Registry(_ => true), outlook);
        ComposeSurface.DirectEditNotKept(gate);

        Assert.False(ComposeSurface.LoadWordUnseen(gate, () => throw new InvalidOperationException("the draft was opened")));
    }

    [Fact]
    public void ARefusedDirectRead_IsFollowedByThePromotionOfTheSameDraft()
    {
        ProcessStamp outlook = new(4100, 638_000_000_000_000_000);
        using OutlookSessionRegistryTests.TempRegistry temp = new();
        OutlookSessionRegistry registry = temp.Registry(_ => true);

        // This Outlook was promoted before, so the editor is read directly. That is refused until the draft's window is activated.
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
        Assert.Empty(inspector.Pages);

        // The route decides how the edit is saved, so it is the one that gave the editor. The next draft reads directly again.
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
    /// winmail.dat. So one place in all of OutlookAI's programs names the pages, on a draft it closes without saving.
    /// </summary>
    [Fact]
    public void ProductCode_NamesOutlooksFormPagesOnce_OnADraftThatIsClosedUnsaved()
    {
        string root = RepoPaths.RepoRoot();
        string[] places =
        {
            "McpServer/OutlookAI.Core", "McpServer/OutlookAI.Core.AddIn", "McpServer/OutlookAI.McpServer", "McpServer/OutlookAI.ComHost", "McpServer/OutlookAI.RemediationTools",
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
                    found.Add(SourceText.TypeIn(file));
                }
            }
        }

        Assert.Equal(new[] { "ComposeSurface" }, found);
        const string surface = "McpServer/OutlookAI.Core/Com/ComposeSurface";
        string[] code = SourceText.Lines(SourceText.OfType(surface));
        string adds = SourceText.CodeOnly(SourceText.MemberBody(code, "private static void AddTheMessagePage(object inspector)", "        ", surface));
        Assert.Contains("ModifiedFormPages", adds, StringComparison.Ordinal);
        string uses = SourceText.CodeOnly(SourceText.MemberBody(code, "private static bool ThePageGivesAnEditor(Func<object?> openDraft)", "        ", surface));
        Assert.Contains("AddTheMessagePage(inspector!);", uses, StringComparison.Ordinal);
        Assert.Contains("CloseUnsaved(inspector);", uses, StringComparison.Ordinal);
        string closes = SourceText.CodeOnly(SourceText.MemberBody(code, "internal static void CloseUnsaved(object? inspector)", "        ", surface));
        Assert.Contains(".Close(OlDiscard)", closes, StringComparison.Ordinal);
        Assert.DoesNotContain("OlSave", closes, StringComparison.Ordinal);
        Assert.DoesNotContain("OlSave", uses, StringComparison.Ordinal);
        Assert.DoesNotContain(".Save(", uses, StringComparison.Ordinal);
        Assert.Equal(2, code.Count(l => l.Contains("AddTheMessagePage(", StringComparison.Ordinal)));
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

        /// <summary>As a window-less Outlook does whose direct read fails.</summary>
        public bool RefusesUntilActivated { get; init; }

        /// <summary>As a window-less Outlook does that has not loaded Word: the page loads it.</summary>
        public bool RefusesUntilLoaded { get; init; }

        /// <summary>Whatever is done.</summary>
        public bool RefusesAlways { get; init; }

        public int Activations { get; private set; }

        public List<string> Pages { get; } = new();

        /// <summary>How the window was closed, each time.</summary>
        public List<int> Closes { get; } = new();

        /// <summary>The editor, or Outlook's refusal.</summary>
        public object? WordEditor => RefusesAlways || (RefusesUntilActivated && Activations == 0) || (RefusesUntilLoaded && Pages.Count == 0)
            ? throw new COMException("The operation failed.", RefusedByOutlook)
            : Editor;

        public object ModifiedFormPages => new StandInPages(Pages);

        public void Activate() => Activations++;

        public void Close(int how) => Closes.Add(how);
    }

    /// <summary>The pages of a draft's window; public, because the product adds one late-bound.</summary>
    public sealed class StandInPages
    {
        private readonly List<string> _added;

        public StandInPages(List<string> added) => _added = added;

        public object Add(string name)
        {
            _added.Add(name);
            return new object();
        }
    }

    /// <summary>A stored draft opened by its id; public, because the product reads it late-bound.</summary>
    public sealed class StandInDraft
    {
        /// <summary>Its window, never shown.</summary>
        public object? GetInspector { get; init; }
    }

    /// <summary>The mail in a draft's window; public, because the product writes it late-bound.</summary>
    public sealed class StandInMail
    {
        private int _importance;

        public StandInMail(int importance) => _importance = importance;

        /// <summary>Whether every value after the first is taken without effect.</summary>
        public bool KeepsTheFirstValueWritten { get; init; }

        /// <summary>How many values after the first are refused with an error.</summary>
        public int RefusesToTakeBack { get; init; }

        public int Saves { get; private set; }

        public void Save() => Saves++;

        /// <summary>Every value written, in order.</summary>
        public List<int> Written { get; } = new();

        public int Importance
        {
            get => _importance;
            set
            {
                Written.Add(value);
                if (Written.Count > 1 && Written.Count <= 1 + RefusesToTakeBack)
                {
                    throw new COMException("busy", RefusedByOutlook);
                }

                if (!KeepsTheFirstValueWritten || Written.Count == 1)
                {
                    _importance = value;
                }
            }
        }
    }
}
