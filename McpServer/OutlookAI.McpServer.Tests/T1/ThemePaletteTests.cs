// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every text the add-in draws can be read on what it stands on. Until 2026-12-28 the grey of all explanations in the
/// light look came to 3.76 to 1, the links to 4.31 and 3.78, and the tabs of OutlookAI Settings that are not selected to 2.66;
/// WCAG 2.1 asks for 4.5 to 1 for text of this size.
/// </summary>
[Trait("Category", "T1")]
public sealed class ThemePaletteTests
{
    private const double Readable = 4.5;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EveryTextCanBeReadOnWhatItStandsOn(bool dark)
    {
        ThemePalette palette = ThemePalette.For(contrastTheme: false, dark);
        Assert.Equal(dark, palette.IsDark);

        (string What, Color Text, Color On)[] pairs =
        [
            ("text", palette.Text, palette.Background),
            ("an explanation", palette.SecondaryText, palette.Background),
            ("the title and a link", palette.Accent, palette.Background),
            ("the link of an update that failed", palette.LinkError, palette.Background),
            ("a status that went wrong", palette.StatusError, palette.Background),
            ("a status that went well", palette.StatusSuccess, palette.Background),
            ("what a person types", palette.Text, palette.TextBoxBackground),
            ("a button", palette.ButtonText, palette.ButtonFace),
            ("a tab that is not selected", palette.Text, palette.RestingTab),
        ];
        string[] tooLow = [.. pairs.Where(p => Contrast(p.Text, p.On) < Readable).Select(p => $"{p.What}: {Contrast(p.Text, p.On):0.00}")];
        Assert.Empty(tooLow);
    }

    /// <summary>
    /// A button that is switched off in the dark look, as nearly all of them are while Claude works, looks it and can still be
    /// read: Windows Forms wrote its caption in a darker shade of the button, at about 1.6 to 1. WCAG 2.1 asks 3 to 1 of a
    /// part that has to be seen, and nothing of one that is switched off.
    /// </summary>
    [Fact]
    public void AButtonThatIsSwitchedOffCanBeReadInTheDarkLook()
    {
        double off = Contrast(ThemePalette.Dark.SwitchedOffText, ThemePalette.Dark.ButtonFace);
        double on = Contrast(ThemePalette.Dark.ButtonText, ThemePalette.Dark.ButtonFace);
        Assert.InRange(off, 3.0, on / 2);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AContrastThemeOfWindowsKeepsItsOwnColours(bool dark)
    {
        ThemePalette palette = ThemePalette.For(contrastTheme: true, dark);
        Assert.False(palette.IsDark); // Windows draws the boxes itself then, but not the buttons: it lights up the one with the keyboard
        Assert.True(palette.PlainButtons);
        Color[] colours =
        [
            palette.Background, palette.TextBoxBackground, palette.Text, palette.SecondaryText, palette.Accent, palette.Border,
            palette.StatusError, palette.StatusSuccess, palette.LinkError, palette.ButtonFace, palette.ButtonText, palette.SwitchedOffText,
        ];
        Assert.All(colours, colour => Assert.True(colour.IsSystemColor, colour + " is not one of Windows' own"));
    }

    /// <summary>WCAG 2.1's contrast ratio: 1 for the same colour, 21 for black on white.</summary>
    private static double Contrast(Color one, Color other)
    {
        double a = Luminance(one), b = Luminance(other);
        return (Math.Max(a, b) + 0.05) / (Math.Min(a, b) + 0.05);
    }

    private static double Luminance(Color colour) =>
        (0.2126 * Channel(colour.R)) + (0.7152 * Channel(colour.G)) + (0.0722 * Channel(colour.B));

    private static double Channel(byte value)
    {
        double part = value / 255.0;
        return part <= 0.03928 ? part / 12.92 : Math.Pow((part + 0.055) / 1.055, 2.4);
    }
}
