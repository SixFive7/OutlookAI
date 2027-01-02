// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using System.Xml.Linq;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's ribbon callbacks bind when the add-in compiles, not when Office calls them. A ribbon control's
/// <c>Context</c>, the window the ribbon belongs to, is a VARIANT, and the add-in embeds its interop types, so it is
/// typed <c>dynamic</c>. Passed on as it is, it makes the whole call bind at run time and its result dynamic too.
/// <c>pane.Visible</c> then binds against VSTO's own pane class, which is internal: the binder falls back to
/// <c>object</c>, which has no <c>Visible</c>, and the callback throws at every refresh of the ribbon, so the AI
/// Assistant button never shows the pane as open.
/// <para>
/// No test here can load the add-in, a VSTO assembly for the .NET Framework, so this reads its source: every
/// <c>control.Context</c> in what <c>OutlookAI.csproj</c> compiles is cast to <c>object</c>, and the callback that says
/// whether the button is pressed gives its pane a type. <c>T2/LivePaneTests</c> reads the button itself, through the
/// add-in's automation object.
/// </para>
/// </summary>
public sealed class RibbonCallbackBindingTests
{
    [Fact]
    public void EveryUseOfARibbonControlsContext_IsCastToObject()
    {
        int uses = 0;
        List<string> uncast = new List<string>();
        foreach (string file in AddInSources())
        {
            string code = WithoutComments(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), file)));
            foreach (Match use in Regex.Matches(code, @"\bcontrol\s*\.\s*Context\b"))
            {
                uses++;
                if (!Regex.IsMatch(code.Substring(0, use.Index), @"\(\s*object\s*\)\s*$"))
                {
                    uncast.Add(file + ": ..." + code.Substring(Math.Max(0, use.Index - 60), Math.Min(code.Length - Math.Max(0, use.Index - 60), 90)).Replace('\n', ' '));
                }
            }
        }

        Assert.True(uses >= 2, "the add-in's sources use control.Context " + uses + " time(s); the ribbon's two callbacks alone use it twice, so this no longer reads what it means to.");
        Assert.True(uncast.Count == 0, "control.Context passed on as dynamic, so the call binds at run time:\n" + string.Join("\n", uncast));
    }

    [Fact]
    public void ThePressedCallback_TypesItsPane()
    {
        string body = Callback("Ribbon", "public bool GetAIAssistantPressed(Office.IRibbonControl control)");
        Assert.Contains("object window = (object)control.Context;", body, StringComparison.Ordinal);
        Assert.Contains("CustomTaskPane pane = Globals.ThisAddIn.FindPaneForWindow(window);", body, StringComparison.Ordinal);
    }

    /// <summary>
    /// Outlook keeps a closed mail's window behind, hidden, for as long as the add-in holds a reference to it, and Office
    /// asks the pressed callback again and again: each call lets go of the window and of the control that names it.
    /// </summary>
    [Fact]
    public void BothCallbacks_LetGoOfTheWindowTheyWereHanded()
    {
        Assert.Matches(
            @"finally\s*\{\s*ThisAddIn\.ReleaseCom\(window\);\s*ThisAddIn\.ReleaseCom\(control\);\s*\}",
            Callback("Ribbon", "public bool GetAIAssistantPressed(Office.IRibbonControl control)"));
        Assert.Contains(
            "ThisAddIn.ReleaseCom(control);",
            Callback("Ribbon", "public void OnAIAssistantToggle(Office.IRibbonControl control, bool pressed)"),
            StringComparison.Ordinal);
        Assert.Matches(@"finally\s*\{\s*ReleaseCom\(reply\);\s*ReleaseCom\(context\);\s*\}", Callback("ThisAddIn", "public void ToggleTaskPane(object context)"));
    }

    /// <summary>
    /// The pane, the add-in's handlers and the ribbon's callback each have a reference of their own to a window and each let go
    /// of it, whoever made the pane and whatever fails on the way. So nobody has to know who else holds one.
    /// </summary>
    [Fact]
    public void WhoeverHoldsAWindow_LetsGoOfIt_AndOnePlaceMakesThePane()
    {
        string pane = SourceText.CodeOnly(SourceText.OfType("TaskPane/AITaskPane"));
        Assert.Contains("_owningInspector = (Outlook.Inspector)ThisAddIn.AnotherReference(inspector);", pane, StringComparison.Ordinal);
        Assert.Contains("_owningExplorer = (Outlook.Explorer)ThisAddIn.AnotherReference(explorer);", pane, StringComparison.Ordinal);
        Assert.Matches(
            @"object window = \(object\)_owningInspector \?\? _owningExplorer;\s*_owningInspector = null;\s*_owningExplorer = null;\s*ThisAddIn\.ReleaseCom\(window\);",
            Callback("TaskPane/AITaskPane", "partial void DisposeCustomResources()"));

        // A window that cannot be listened to any more as it closes still loses its pane and its reference.
        Assert.Matches(
            @"events\.Close -= closeHandler;\s*\}\s*catch \(Exception ex\) \{[^}]*\}\s*RemovePaneForWindow\(inspector\);\s*ReleaseCom\(inspector\);\s*\};",
            Callback("ThisAddIn", "private void Inspectors_NewInspector("));
        Assert.Matches(
            @"events\.Close -= closeHandler;\s*\}\s*catch \(Exception ex\) \{[^}]*\}\s*RemovePaneForWindow\(explorer\);\s*if \(_hookedExplorers\.Remove\(hooked\)\)\s*ReleaseCom\(explorer\);\s*\};",
            Callback("ThisAddIn", "private bool HookExplorer("));
        Assert.Matches(@"finally\s*\{\s*ReleaseCom\(item\);\s*\}", Callback("ThisAddIn", "private void Explorer_InlineResponse("));
        Assert.Matches(@"finally\s*\{\s*ReleaseCom\(item\);\s*\}", Callback("ThisAddIn", "private bool ShowTaskPaneForInspector("));

        // A pane that Outlook does not take, or that does not come up, goes at once: it listens to events that would keep it until
        // Outlook closes, and half made it would count as the window's pane at the next look.
        Assert.Single(Regex.Matches(SourceText.CodeOnly(SourceText.OfType("ThisAddIn")), @"new AITaskPane\("));
        Assert.Matches(
            @"(?s)try\s*\{\s*CustomTaskPane pane = CustomTaskPanes\.Add\(.*pane\.Visible = true;\s*return control;\s*\}\s*catch\s*\{\s*RemovePaneForWindow\(window\);\s*control\.Dispose\(\);\s*throw;\s*\}",
            Callback("ThisAddIn", "private AITaskPane MakePane("));
    }

    /// <summary>
    /// A program that calls the add-in while it starts or closes is told that nothing was done. On the thread of the call, a
    /// settings window would show and never answer.
    /// </summary>
    [Fact]
    public void TheAutomationObject_WorksOnOutlooksOwnThreadAlone()
    {
        string body = Callback("AddInAutomation", "private static void OnUiThread(Action action)");

        Assert.Matches(@"if \(ui == null \|\| ui\.IsDisposed\)\s*throw new InvalidOperationException\(""OutlookAI is starting or closing\.""\);", body);
        Assert.Matches(@"if \(ui\.InvokeRequired\)\s*ui\.Invoke\(action\);\s*else\s*action\(\);", body);
        Assert.Single(Regex.Matches(body, @"(?<!\.)\baction\(\)"));
    }

    /// <summary>One member's code in one of the add-in's types, without its comments.</summary>
    private static string Callback(string type, string declarationStart) => SourceText.CodeOnly(SourceText.MemberBody(
        SourceText.Lines(SourceText.OfType(type)), declarationStart, "        ", type));

    /// <summary>The C# files <c>OutlookAI.csproj</c> compiles, relative to the repository's root.</summary>
    private static IReadOnlyList<string> AddInSources()
    {
        XDocument project = XDocument.Load(Path.Combine(RepoPaths.RepoRoot(), "OutlookAI.csproj"));
        List<string> files = project.Descendants()
            .Where(e => e.Name.LocalName == "Compile")
            .Select(e => (string?)e.Attribute("Include"))
            .Where(f => f != null && f.EndsWith(".cs", StringComparison.OrdinalIgnoreCase))
            .Select(f => f!.Replace('\\', Path.DirectorySeparatorChar))
            .ToList();
        Assert.Contains("Ribbon.cs", files);
        return files;
    }

    private static string WithoutComments(string code) => Regex.Replace(code, @"/\*.*?\*/|//[^\n]*", " ", RegexOptions.Singleline);
}
