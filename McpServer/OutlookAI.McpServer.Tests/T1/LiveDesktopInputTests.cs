// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the live tests do to the desktop of a test machine, where Outlook can show a real mailbox too: a key or a click goes only
/// to the window the test names, and a picture is taken only where the test is about one.
/// </summary>
public sealed class LiveDesktopInputTests
{
    /// <summary>The types of the live tests, and of what they share with the other tests, whose code matches.</summary>
    private static string[] TypesWith(string pattern) => new[] { "T2", "T3", "Support" }
        .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(RepoPaths.TestProjectDir(), folder), "*.cs").Select(file => folder + "/" + SourceText.TypeIn(file)))
        .Distinct()
        .Where(type => Regex.IsMatch(SourceText.CodeOnly(SourceText.LiveSource(type)), pattern))
        .ToArray();

    [Fact]
    public void KeysAndClicks_AreSentByOneClass_WhichLooksFirstWhereTheyGo()
    {
        Assert.Equal(new[] { "T2/" + nameof(TestInput) }, TypesWith(@"\b(?:SendInput|keybd_event|mouse_event|SendKeys)\b"));

        (string Name, string Code)[] sending = SourceText.Members(SourceText.LiveSource(nameof(TestInput)))
            .Select(m => (m.Name, Code: SourceText.CodeOnly(m.Text)))
            .Where(m => m.Code.Contains("internal static bool", StringComparison.Ordinal) && Regex.IsMatch(m.Code, @"(?<!\.)\bSend\(")).ToArray();
        Assert.Equal(new[] { nameof(TestInput.Type), nameof(TestInput.Press), nameof(TestInput.Click), nameof(TestInput.TurnTheWheel) }, sending.Select(m => m.Name));
        Assert.All(sending, m =>
        {
            Match look = Regex.Match(m.Code, @"\b(?:IsInFront|PointsAt)\(window\b");
            Assert.True(look.Success && look.Index < Regex.Match(m.Code, @"(?<!\.)\bSend\(").Index, m.Name + " sends before it looks which window gets it");
        });
    }

    [Fact]
    public void AWindowThatIsNotInFront_GetsNothing()
    {
        foreach (IntPtr window in new[] { IntPtr.Zero, new IntPtr(-1) })
        {
            Assert.False(TestInput.Type(window, 'x'));
            Assert.False(TestInput.Press(window, TestInput.TabKey));
        }

        Assert.False(TestInput.Click(IntPtr.Zero, 0, 0));
        Assert.False(TestInput.TurnTheWheel(IntPtr.Zero, 0, 0, 1));
    }

    [Fact]
    public void APictureOfTheScreen_IsTakenByTheTestThatIsAboutOneAlone()
    {
        Assert.Equal(new[] { "T2/" + nameof(LivePanePictureTests) }, TypesWith(@"\b(?:CopyFromScreen|BitBlt|PrintWindow)\b"));
    }
}
