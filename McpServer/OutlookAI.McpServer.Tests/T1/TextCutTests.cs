// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The one way to cut a text short, which never leaves half an emoji.</summary>
public sealed class TextCutTests
{
    /// <summary>"ab", an emoji of two characters, "cd".</summary>
    private const string Text = "ab\U0001F600cd";

    [Theory]
    [InlineData(0, "")]
    [InlineData(1, "a")]
    [InlineData(2, "ab")]
    [InlineData(3, "ab")]
    [InlineData(4, "ab\U0001F600")]
    [InlineData(5, "ab\U0001F600c")]
    [InlineData(6, Text)]
    [InlineData(7, Text)]
    public void ACutNeverLeavesHalfAnEmoji(int most, string start)
    {
        Assert.Equal(start, TextCut.Start(Text, most));
    }

    [Theory]
    [InlineData(0, "...")]
    [InlineData(3, "ab...")]
    [InlineData(5, "ab\U0001F600c...")]
    [InlineData(6, Text)]
    public void OnlyATextThatIsCutGetsTheMark(int most, string start)
    {
        Assert.Equal(start, TextCut.Start(Text, most, "..."));
    }

    [Fact]
    public void ACutBetweenTwoEmojisKeepsTheFirstWhole()
    {
        Assert.Equal("\U0001F600", TextCut.Start("\U0001F600\U0001F601", 2));
        Assert.Equal("\U0001F600", TextCut.Start("\U0001F600\U0001F601", 3));
        Assert.Equal(string.Empty, TextCut.Start("\U0001F600\U0001F601", 1));
    }

    /// <summary>The places that cut a text short, each with what it makes of one.</summary>
    private static readonly Dictionary<string, Func<string, string>> Places = new(StringComparer.Ordinal)
    {
        ["the first lines of a signature"] = SignatureExcerpt,
        ["Claude's own words about a failure"] = ClaudeFailure.Cut,
        ["what is kept of Claude's error output"] = text =>
        {
            var kept = new StringBuilder();
            ClaudeStream.Keep(kept, text, 100);
            return kept.ToString();
        },
        ["what RegisterAI printed"] = text =>
        {
            Assert.False(RegisterAiDocument.TryRead(new RegisterAiRun(0, text, "", false, null), out _, out RegisterAiProblem? problem));
            return problem!.Log;
        },
        ["the title Claude gives a mail"] = text => DraftAnswer.Read("[[title: " + text + "]]\nHello", null, null).Title!,
        ["the name of an attached file, for Claude"] = text => DraftFile.ByName(text, false, 1, "hash", "file", "of a kind Claude cannot read").Name,
        ["the text of a table in a list"] = text => ObjectTokens.TableNote(text, ObjectTokens.ShortNoteLimit),
        ["an ID that is none"] = text => OutlookIds.DescribeStoreIdProblem("store", text),
        ["the user's word to send"] = text => SendApproval.NormaliseUserDirection(text)!,
        ["the name of a saved attachment"] = text => AttachmentFileWriter.Fit(text, ".txt", 120),
    };

    public static TheoryData<string> PlaceNames => new(Places.Keys);

    /// <summary>
    /// Emojis alone, once from an even place and once from an odd one: whatever the limit, one of the two has it in the
    /// middle of an emoji. Half of one cannot be written as UTF-8.
    /// </summary>
    [Theory]
    [MemberData(nameof(PlaceNames))]
    public void NoPlaceThatCutsATextLeavesHalfAnEmoji(string place)
    {
        string emojis = string.Concat(Enumerable.Repeat("\U0001F600", 700));
        foreach (string text in new[] { emojis, "a" + emojis })
        {
            string shown = Places[place](text);
            Assert.InRange(shown.Length, 50, 1000);
            _ = new UTF8Encoding(false, throwOnInvalidBytes: true).GetBytes(shown);
        }
    }

    private static string SignatureExcerpt(string text)
    {
        using var folder = new TempSignatureFolder();
        return SignatureCatalog.TryReadExcerpt(folder.Write("Emoji.txt", text, Encoding.UTF8), null)!;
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
        Assert.Equal(lines, TextCut.TipLines(text));
        string word = new string('x', 200);
        Assert.Equal(word, TextCut.TipLines(word));
    }
}
