// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Characters that a mail does not show can carry a message past the person who sends it. They come out of every text an AI
/// writes, and what makes a letter or an emoji what it is stays.
/// </summary>
public sealed class UnseenCharactersTests
{
    private const string Scotland = "\U0001F3F4\U000E0067\U000E0062\U000E0073\U000E0063\U000E0074\U000E007F";
    private const string Heart = "\u2764\uFE0F";
    private const string Family = "\U0001F468\u200D\U0001F469\u200D\U0001F467";

    public static TheoryData<string, string> Texts() => new()
    {
        { "On Mon\U000E0041\U000E0042day.", "On Monday." },
        { "On Mon\uFE01\uFE02\U000E0101\U000E0102day.", "On Mon\uFE01day." },
        { "On\uFE01 Monday \uFE01\uFE02.", "On\uFE01 Monday ." },
        { "On Mon\u200B\u2060\u2063\uFEFFday.", "On Monday." },
        { "The\u0013 plan\u0007", "The plan" },
        { "Great " + Heart + Scotland + Family + "!", "Great " + Heart + Scotland + Family + "!" },
        { "\u0645\u06CC\u200C\u062E\u0648\u0627\u0647\u0645\tone\r\ntwo", "\u0645\u06CC\u200C\u062E\u0648\u0627\u0647\u0645\tone\r\ntwo" },
    };

    [Theory]
    [MemberData(nameof(Texts))]
    public void NothingThatNobodySees_GoesIn_ThroughThePaneOrThroughAnAiApp(string written, string shown)
    {
        Assert.Equal(shown, UnseenCharacters.Without(written));
        Assert.Equal(shown, DraftAnswer.Read(written, sent: "Old.", request: null).Text);
        Assert.Equal("<p>" + shown + "</p>", HtmlFragmentNormalizer.Normalize("<p>" + written + "</p>").Html);
    }

    /// <summary>HTML can spell each character as a number.</summary>
    [Theory]
    [InlineData("<p>On Mon&#xE0041;&#917570;day.</p>", "<p>On Monday.</p>")]
    [InlineData("<p>On Mon&#xFE01;&#xFE02;&#65027;day.</p>", "<p>On Mon&#xFE01;day.</p>")]
    [InlineData("<p>\u2764&#xFE0F; &amp; &#8364;5</p>", "<p>\u2764&#xFE0F; &amp; &#8364;5</p>")]
    public void OneThatHtmlSpellsAsANumber_IsSeenToo(string written, string shown) =>
        Assert.Equal(shown, HtmlFragmentNormalizer.Normalize(written).Html);

    /// <summary>The line a person wrote, or had already, comes back from the AI as it was; only what the AI wrote is looked at.</summary>
    [Fact]
    public void ALineThatStoodInTheDraft_StaysAsItWas()
    {
        const string stood = "Site\u200BA is open.";

        Assert.Equal(
            stood + "\nSiteB is closed.",
            DraftAnswer.Read(stood + "\nSite\u200BB is closed.", sent: stood + "\rSiteB is open.", request: null).Text);
        Assert.Equal("The plan", DraftAnswer.Read("[[title: The\U000E0041 plan]]\nText", sent: "Text", request: null).Title);
    }
}
