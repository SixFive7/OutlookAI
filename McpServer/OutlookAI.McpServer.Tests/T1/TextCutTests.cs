using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>T1: the one way to cut a text short, which never leaves half an emoji (Q154).</summary>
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
}
