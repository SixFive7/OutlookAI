using System.Drawing;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pictures of the AI pane that README.md shows, <c>Docs/screenshot-light.png</c> and <c>screenshot-dark.png</c>,
/// taken on a test guest, so that they can be taken again when the pane changes: the tested add-in's pane beside a draft of
/// the run's own, in Office's light and in its dark theme, once with its answer in and once while the stand-in for Claude
/// Code works. Only the pane is in them, and nothing in it but made-up text. A guest's run brings back what its tests wrote,
/// so each picture is a line of the output, in base64:
/// <c>Invoke-LiveTierOnGuest.ps1 -WithAddIn -FilterSuffix '&amp;FullyQualifiedName~LivePanePictureTests'</c>. It runs only
/// when it is selected alone (<see cref="Q149RunGate"/>), because Outlook starts anew for each theme.
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LivePanePictureTests
{
    private const string OfficeSettings = @"Software\Microsoft\Office\16.0\Common";
    private const string ThemeValue = "UI Theme";
    private const string ThemeOfAnIdentity = @"\Settings\1186\{00000000-0000-0000-0000-000000000000}";
    private const string Instruction = "Thank them for the quote and ask if week 12 works too.";

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LivePanePictureTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private Q149Run Run => _fixture.Run;

    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    [Trait("Requires", "InteractiveDesktop")]
    public void ThePaneInTheLightAndInTheDarkTheme()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        // Nothing is put back: the guest goes back to its checkpoint after the run, and only this test runs in it.
        using RegistryKey office = Registry.CurrentUser.CreateSubKey(OfficeSettings);
        using RegistryKey identities = office.CreateSubKey(@"Roaming\Identities");
        // 0 is Office's own default, Colorful, and 4 its dark theme.
        foreach ((string name, int theme) in new[] { ("light", 0), ("dark", 4) })
        {
            _fixture.ReleaseService();
            LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
            // As it starts, Office takes the theme from the setting of who is signed in and writes ThemeValue from it.
            foreach (string identity in identities.GetSubKeyNames().Append("Anonymous"))
            {
                using RegistryKey setting = identities.CreateSubKey(identity + ThemeOfAnIdentity);
                setting.SetValue("Data", BitConverter.GetBytes(theme), RegistryValueKind.Binary);
            }

            LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
            office.SetValue(ThemeValue, theme, RegistryValueKind.DWord); // the add-in reads this one, and follows it at once
            Take(name);
        }
    }

    private void Take(string theme)
    {
        // The draft has the one signature there is, so its button is on and the AI has none to choose.
        using TestSignature signature = TestSignature.Create(Run.Marker, theme);
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: signature.Name, bodyAnswer: "Thank you for the quote.\nWould week 12 work too?");
        DraftOutcome draft = _fixture.Service.NewDraft(
            LiveStoreWriteGuard.Writable(Run.Hub, StoreWriteKind.Draft, "new_draft"), Run.Hub, cc: null, Run.TaggedSubject("pane-picture-" + theme),
            "Thank you.", display: true, signature: signature.Name);
        Run.Allow(draft.EntryId);
        try
        {
            IntPtr window = WaitFor("the draft's window with the pane in it", () =>
            {
                IntPtr shown = LiveOutlookTestMailer.ReadOpenDraft(Run.Hub, draft.EntryId, Run.Marker)?.Window ?? IntPtr.Zero;
                return shown != IntPtr.Zero && Button(shown, "Edit current draft") != IntPtr.Zero ? shown : IntPtr.Zero;
            });
            _ = NativeWindows.ShowWindow(window, 3); // SW_MAXIMIZE: a pane that is cut off shows a scroll bar
            LivePaneTests.PaneControls.ParkPointer();
            LivePaneTests.PaneControls.SetText(LivePaneTests.PaneControls.Find(window, "WindowsForms10.EDIT", null), Instruction);

            LivePaneTests.PaneControls.Click(Button(window, "Edit current draft"));
            Says(window, "Done!");
            Picture(window, theme + "-done");

            standIn.Behave(StandInBehaviour.Silent);
            LivePaneTests.PaneControls.Click(Button(window, "Edit current draft"));
            Says(window, "Working... 12 s");
            Picture(window, theme + "-working");
            LivePaneTests.PaneControls.Click(Button(window, "Stop"));
            Says(window, ClaudeProgressText.Stopped);
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Run.Hub, draft.EntryId, Run.Marker);
        }
    }

    private static IntPtr Button(IntPtr window, string caption) =>
        LivePaneTests.PaneControls.Find(window, "WindowsForms10.BUTTON", caption);

    private static void Says(IntPtr window, string status) =>
        _ = WaitFor("the pane to say \"" + status + "\"", () =>
            LivePaneTests.PaneControls.ReadStatus(window).Contains(status, StringComparison.Ordinal) ? window : IntPtr.Zero);

    private static IntPtr WaitFor(string what, Func<IntPtr> look)
    {
        System.Diagnostics.Stopwatch waited = System.Diagnostics.Stopwatch.StartNew();
        while (waited.Elapsed < TimeSpan.FromSeconds(120))
        {
            IntPtr found = look();
            if (found != IntPtr.Zero)
            {
                return found;
            }

            Thread.Sleep(100);
        }

        throw new TimeoutException("Waited two minutes for " + what + ".");
    }

    /// <summary>The pane with Office's title over it, down to the pane's last line.</summary>
    private void Picture(IntPtr window, string name)
    {
        Rectangle button = RectOf(Button(window, "Edit current draft"));
        IntPtr host = IntPtr.Zero;
        _ = TestWin32.EnumChildWindows(window, (child, _) =>
        {
            // Office's own window around the pane, the last and innermost of them.
            if (NativeWindows.ClassNameOf(child) == "MsoCommandBar" && RectOf(child).Contains(button))
            {
                _output.WriteLine("picture " + name + ": a bar around the pane at " + RectOf(child));
                host = child;
            }

            return true;
        }, IntPtr.Zero);
        Assert.True(host != IntPtr.Zero, "Office's window around the pane was not found");
        Rectangle pane = RectOf(host);
        int bottom = pane.Top;
        _ = TestWin32.EnumChildWindows(host, (child, _) =>
        {
            if (NativeWindows.IsWindowVisible(child) && NativeWindows.ClassNameOf(child).StartsWith("WindowsForms10.STATIC", StringComparison.Ordinal))
            {
                bottom = Math.Max(bottom, RectOf(child).Bottom);
            }

            return true;
        }, IntPtr.Zero);
        pane.Height = Math.Min(pane.Bottom, bottom + 12) - pane.Top;

        Assert.True(Q149ForegroundHolder.BringForward(window), "the draft's window did not come to the front: a "
            + NativeWindows.ClassNameOf(TestWin32.GetForegroundWindow()) + " has the foreground");
        for (int y = pane.Top + 5; y < pane.Bottom; y += 20)
        {
            for (int x = pane.Left + 5; x < pane.Right; x += 20)
            {
                IntPtr top = LivePaneTests.PaneControls.TopLevelAt(x, y);
                Assert.True(top == window, "a " + NativeWindows.ClassNameOf(top) + " lies over the pane");
            }
        }

        string folder = Path.Combine(Path.GetTempPath(), Run.Marker);
        string path = ScreenCapture.CapturePart(window, pane, folder, name + ".png");
        _output.WriteLine("PNG " + name + " " + pane.Width + "x" + pane.Height + " " + Convert.ToBase64String(File.ReadAllBytes(path)));
        Directory.Delete(folder, recursive: true);
    }

    private static Rectangle RectOf(IntPtr window)
    {
        _ = NativeWindows.GetWindowRect(window, out NativeWindows.RECT rect);
        return Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
    }
}
