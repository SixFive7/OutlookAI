// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The AI pane's frames and buttons are inside the pane at every width it can have, at every display scale, with any number
/// of quick buttons, with the scroll bar and without it. The rehearsal of the release on 2026-12-28 showed a pane whose
/// frames ran 10 pixels past its right edge at 100 %: <see cref="PaneLayout"/> says how that came. The pane itself is built
/// only on the maintainer's workstation, so the last test holds its source to the layout tested here.
/// </summary>
public sealed class PaneLayoutTests
{
    private static readonly string[] Shipped = { "Proofread", "Revise", "Shorten", "Lengthen", "Formal", "Friendly" };

    /// <summary>The button sets: none, the shipped ones, one that needs a third row, very many, and names at the longest there may be.</summary>
    private static readonly string[][] ButtonSets =
    {
        Array.Empty<string>(),
        Shipped,
        Shipped.Append("Translate").ToArray(),
        Enumerable.Range(1, 40).Select(n => n % 3 == 0 ? "Answer in the language of the sender " + n : "Button " + n).ToArray(),
        new[] { new string('M', PromptDefaults.MaxButtonNameLength), "Make this one sentence shorter and friendlier than it was before now" },
    };

    public static TheoryData<float> Scales => new() { 1f, 1.25f, 1.5f, 2f };

    /// <summary>
    /// A caption's size as a wrapped text has it, 6 by 13 to a character at 100 %: words go to the next line, and a word
    /// that is too long for a line stands out of it, which is what the measure Windows gives does too.
    /// </summary>
    private static Func<int, int, Size> Measure(string[] captions, float scale) => (index, available) =>
    {
        int lines = 1;
        int line = 0;
        int widest = 0;
        foreach (string word in captions[index].Split(' '))
        {
            int width = PaneLayout.Scaled(6 * word.Length, scale);
            int blank = line == 0 ? 0 : PaneLayout.Scaled(6, scale);
            if (line > 0 && line + blank + width > available)
            {
                lines++;
                line = 0;
                blank = 0;
            }

            line += blank + width;
            widest = Math.Max(widest, line);
        }

        return new Size(widest, lines * PaneLayout.Scaled(13, scale));
    };

    private static PaneLayout Lay(int clientWidth, float scale, string[] captions, string status = "") => PaneLayout.For(
        clientWidth, scale, captions.Length, Measure(captions, scale), width => Measure(new[] { status }, scale)(0, width).Height,
        new PaneHeights(PaneLayout.Scaled(26, scale), PaneLayout.Scaled(170, scale), PaneLayout.Scaled(26, scale)));

    /// <summary>
    /// The way out of an error is in the last lines of its text, which the pane cut off after two (seen on the guest: "Claude
    /// Code is not authenticated." and an ellipsis). The line is as high as its text, never lower than it was, and the Stop
    /// button stays below it.
    /// </summary>
    [Theory]
    [InlineData(1f)]
    [InlineData(1.5f)]
    public void TheStatusLineIsAsHighAsItsText(float scale)
    {
        string text = string.Join(" ", Enumerable.Repeat("Run this command in a terminal: claude.", 6));
        int width = PaneLayout.Scaled(260, scale);
        PaneLayout two = Lay(width, scale, Array.Empty<string>(), "Done!");
        PaneLayout all = Lay(width, scale, Array.Empty<string>(), text);

        Assert.Equal(PaneLayout.Scaled(PaneLayout.StatusHeight, scale), two.Status.Height);
        Assert.Equal(Measure(new[] { text }, scale)(0, all.Width).Height, all.Status.Height);
        Assert.True(all.Status.Height > two.Status.Height);
        Assert.Equal(two.Status.Top, all.Status.Top);
        Assert.Equal(two.Stop.Top - two.Status.Bottom, all.Stop.Top - all.Status.Bottom);
    }

    /// <summary>Whether <paramref name="inner"/> stands in a frame this wide, clear of its right edge by the margin on its left.</summary>
    private static bool Within(Rectangle inner, int frameWidth) =>
        inner.Width == 0 || (inner.Left >= 0 && inner.Right <= frameWidth);

    private static void AssertInside(PaneLayout layout, int clientWidth, int buttons, string at)
    {
        foreach ((string name, Rectangle place) in new[]
        {
            ("the frame of the quick buttons", layout.QuickActions), ("the frame of the instruction", layout.Instruction),
            ("the status line", layout.Status), ("Stop", layout.Stop),
        })
        {
            // As much room on the right as on the left, whenever there is any.
            Assert.True(place.Width == 0 || place.Right == clientWidth - place.Left, name + " " + place + at);
        }

        Assert.True(Within(layout.SelectSignature, layout.QuickActions.Width - layout.Left), "Select the best signature " + layout.SelectSignature + at);
        Assert.True(Within(new Rectangle(layout.Left, 0, layout.InnerWidth, 1), layout.Instruction.Width - layout.Left), "what stands in the instruction's frame" + at);
        Assert.True(Within(layout.QuickButtons, layout.QuickActions.Width - layout.Left), "the quick buttons " + layout.QuickButtons + at);
        Rectangle before = Rectangle.Empty;
        for (int i = 0; i < buttons; i++)
        {
            Rectangle button = layout.QuickButton(i);
            Assert.True(Within(button, layout.QuickButtons.Width), "quick button " + i + " " + button + at);
            Assert.True(button.Bottom <= layout.QuickButtons.Height, "quick button " + i + " " + button + " under its area" + at);
            Assert.True(i == 0 || button.Top >= before.Bottom || (button.Top == before.Top && button.Left > before.Right), "quick button " + i + " over the one before it" + at);
            before = button;
        }

        Assert.True(layout.SelectSignature.Top >= layout.QuickButtons.Bottom && layout.SelectSignature.Bottom < layout.QuickActions.Height, "Select the best signature's height" + at);
        Assert.True(
            layout.QuickActions.Bottom < layout.Instruction.Top && layout.Instruction.Bottom < layout.Status.Top && layout.Status.Bottom < layout.Stop.Top,
            "the frames stand under each other" + at);
    }

    [Theory]
    [MemberData(nameof(Scales))]
    public void EverythingIsInsideThePane_AtEveryWidth(float scale)
    {
        foreach (string[] captions in ButtonSets)
        {
            for (int width = 0; width <= PaneLayout.Scaled(900, scale); width++)
            {
                AssertInside(Lay(width, scale, captions), width, captions.Length, $" at {width} wide, {scale:P0}, {captions.Length} button(s)");
            }
        }
    }

    /// <summary>
    /// The pane as the last release drew it: at its design's width the frames, the buttons and what stands under them are where
    /// the fixed numbers of 3.1 had them, 30 higher since the pane has no heading of its own.
    /// </summary>
    [Fact]
    public void TheShippedButtons_AtTheDesignsWidth_StandAsTheyDidInTheLastRelease()
    {
        PaneLayout layout = Lay(PaneLayout.DesignWidth, 1f, Shipped);

        Assert.Equal(new Rectangle(10, 10, 240, 122), layout.QuickActions);
        Assert.Equal(new Rectangle(10, 88, 220, 26), layout.SelectSignature);
        Assert.Equal(new Rectangle(10, 137, 240, PaneLayout.InstructionHeight), layout.Instruction);
        Assert.Equal(new Rectangle(10, 312, 240, 32), layout.Status);
        Assert.Equal(new Point(10, 22), layout.QuickButtons.Location);
        Assert.Equal(
            new[] { new Rectangle(0, 0, 70, 28), new Rectangle(75, 0, 70, 28), new Rectangle(150, 0, 70, 28), new Rectangle(0, 33, 70, 28), new Rectangle(75, 33, 70, 28), new Rectangle(150, 33, 70, 28) },
            Enumerable.Range(0, 6).Select(layout.QuickButton));
    }

    /// <summary>
    /// The scroll bar takes its width off the pane as soon as what is laid out is taller than the pane, and gives it back when
    /// it no longer is. Whatever the pane's width and height, and whether the bar was there before: once it has settled,
    /// everything is inside what the bar leaves.
    /// </summary>
    [Theory]
    [MemberData(nameof(Scales))]
    public void EverythingIsInsideThePane_BesideAScrollBar(float scale)
    {
        int bar = PaneLayout.Scaled(17, scale);
        int withBar = 0;
        foreach (string[] captions in ButtonSets)
        {
            for (int height = 200; height <= 900; height += 50)
            {
                for (int width = 60; width <= 500; width += 7)
                {
                    foreach (bool shownBefore in new[] { false, true })
                    {
                        int full = PaneLayout.Scaled(width, scale);
                        int client = shownBefore ? full - bar : full;
                        PaneLayout? layout = null;
                        PaneLayout.Settle(() => client, given =>
                        {
                            layout = Lay(given, scale, captions);
                            client = layout.Instruction.Bottom > PaneLayout.Scaled(height, scale) ? full - bar : full;
                        });

                        Assert.NotNull(layout);
                        Assert.True(layout.QuickActions.Right <= client - layout.Left && layout.Instruction.Right <= client - layout.Left,
                            $"{layout.QuickActions} in {client}, {scale:P0}, {captions.Length} button(s), {height} high, bar before: {shownBefore}");
                        withBar += client < full ? 1 : 0;
                    }
                }
            }
        }

        Assert.True(withBar > 100, "the scroll bar must have shown in this test: " + withBar);
    }

    /// <summary>A bar that is needed at one width only would come and go for ever: the narrower layout is kept, inside either way.</summary>
    [Fact]
    public void ABarThatIsNeededAtOneWidthOnly_EndsWithTheNarrowerLayout()
    {
        int client = 264;
        var given = new List<int>();

        PaneLayout.Settle(() => client, width =>
        {
            given.Add(width);
            client = width == 264 ? 247 : 264;
        });

        Assert.Equal(new[] { 264, 247, 247 }, given);
    }

    [Theory]
    [InlineData("", "")]
    [InlineData("Short.", "Short.")]
    [InlineData("One line.\nAnother.\r\n\r\nA third.", "One line.\nAnother.\r\n\r\nA third.")]
    [InlineData(
        "Rewrite this email so that it says the same in fewer words, and keep the greeting, the names and every date as they are.\nWrite nothing else.",
        "Rewrite this email so that it says the same in fewer words, and keep the\ngreeting, the names and every date as they are.\nWrite nothing else.")]
    public void ATooltip_IsBrokenIntoLinesAPersonCanRead(string text, string lines)
    {
        Assert.Equal(lines, PaneLayout.TipLines(text));
        string word = new string('x', 200);
        Assert.Equal(word, PaneLayout.TipLines(word));
    }

    /// <summary>
    /// The pane follows the layout and nothing else: every layout of the pane is looked at, whoever caused it, the widths come
    /// from the pane's own width, and no control in a frame keeps a distance to the frame's right edge by itself.
    /// </summary>
    [Fact]
    public void ThePane_TakesEveryWidthFromTheLayout()
    {
        const string path = "TaskPane/AITaskPane.cs";
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string designer = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.Designer.cs"));

        string onLayout = SourceText.CodeOnly(SourceText.MemberBody(pane, "protected override void OnLayout(", "        ", path));
        Assert.Matches(@"base\.OnLayout\(e\);\s*if \(_placed == null \|\| _placing \|\| StandsAsPlaced\(\)\)\s*return;\s*LayoutPane\(\);", onLayout);
        string layoutPane = SourceText.CodeOnly(SourceText.MemberBody(pane, "private void LayoutPane(", "        ", path));
        Assert.Contains("() => ClientSize.Width,", layoutPane, StringComparison.Ordinal);
        Assert.Contains("AdjustFormScrollbars(AutoScroll);", layoutPane, StringComparison.Ordinal);
        string place = SourceText.CodeOnly(SourceText.MemberBody(pane, "private void Place(", "        ", path));
        foreach (string control in new[] { "grpQuickActions.SetBounds(", "pnlQuickButtons.Bounds", "btnSelectSignature.Bounds", "PlaceBelow(grpInstruction", "PlaceBelow(lblStatus", "PlaceBelow(btnStop", "layout.InnerWidth" })
        {
            Assert.Contains(control, place, StringComparison.Ordinal);
        }

        Assert.Contains("StatusTextHeight,", place, StringComparison.Ordinal);
        Assert.Contains("LayoutPane();", SourceText.CodeOnly(SourceText.MemberBody(pane, "private void ShowStatus(", "        ", path)), StringComparison.Ordinal);

        string[] anchored = designer.Split('\n').Where(l => l.Contains(".Anchor = ", StringComparison.Ordinal))
            .Select(l => l.Trim().Split('.')[1]).OrderBy(n => n, StringComparer.Ordinal).ToArray();
        Assert.Equal(new[] { "btnStop", "grpInstruction", "grpQuickActions", "lblStatus" }, anchored);
    }
}
