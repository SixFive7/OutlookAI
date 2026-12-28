using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The signature of a saved draft in a format that stores no mark for it, told by its words (<see cref="UnmarkedSignature"/>;
/// question 223, 2026-12-28): until then a new text took its place, and a new signature came in beside it. Where it stands
/// is a pure function; that a write then leaves it is shown on a <see cref="FakeWordDocument"/>, and in Outlook by
/// <c>T2/LivePlainTextDraftTests</c>.
/// </summary>
public sealed class UnmarkedSignatureTests
{
    private const string Quoted = "-----Original Message-----|From: A. Sender <a.sender@example.com> |Sent: Monday, 28 December 2026 10:00|To: B. Reader|Subject: The question||Could you say when?|";

    private static readonly string[] Signatures =
    {
        DraftCharacters.Of("J. Voorbeeld"),
        DraftCharacters.Of("Met vriendelijke groet, J. Voorbeeld www.example.com"),
        DraftCharacters.Of("Somebody else"),
    };

    [Fact]
    public void ASignature_IsKnownByItsWords_TheLongerOneOfTwo()
    {
        const string mine = "On Monday.\r\n\r\n";
        const string signature = "Met vriendelijke groet,\r\nJ. Voorbeeld\r\n\r\nwww.example.com <http://www.example.com/>";
        string text = mine + signature + " \r\n\r\n" + Quoted.Replace("|", "\r\n", StringComparison.Ordinal);

        (int Start, int End)? found = UnmarkedSignature.Find(text, UnmarkedQuote.FindHeader(text), Signatures);

        Assert.Equal(mine.Length, found!.Value.Start);
        Assert.Equal(signature + " ", text[found.Value.Start..found.Value.End]);
        Assert.Equal((0, 12), UnmarkedSignature.Find("J. Voorbeeld", 12, Signatures));
        Assert.Equal((5, 17), UnmarkedSignature.Find("Yes.\rJ. Voorbeeld\r\r", 19, Signatures));
    }

    [Theory]
    [InlineData("On Monday, J. Voorbeeld\r\n")] // his name in a sentence
    [InlineData("J. Voorbeeld\r\nis on leave\r\n")] // and above other text
    [InlineData("")]
    [InlineData(null)]
    public void WhatIsNotASignature_IsNotTakenForOne(string? text)
    {
        Assert.Null(UnmarkedSignature.Find(text, text?.Length ?? 0, Signatures));
        Assert.Null(UnmarkedSignature.Find("J. Voorbeeld", 12, Array.Empty<string>()));
    }

    /// <summary>
    /// A signature with a picture, and a draft with it as its mail left Outlook on 2026-12-28 (mail 47 of run
    /// 20261228-083605-indexed-50bc5e0d3bf8): in plain text empty lines are all that is left of the picture. An update that
    /// did not know it for a signature replaced it, 3 of 3.
    /// </summary>
    [Fact]
    public void ASignatureWithAPicture_IsKnownInPlainText_WhereThePictureIsGone()
    {
        string known = DraftCharacters.OfHtml(
            "<html><body><p>Met vriendelijke groet,</p><p>J. Voorbeeld</p>"
            + "<p><img width=\"1\" height=\"1\" src=\"J_files/logo.png\" alt=\"logo\"></p></body></html>");
        FakeWordDocument draft = FakeWordDocument.Draft("Line one.|Line two.||Met vriendelijke groet,|J. Voorbeeld||");

        Assert.True(UnmarkedSignature.Mark(draft, new[] { known }));
        Write(draft, "The second.");

        Assert.Equal("The second.\r\rMet vriendelijke groet,\rJ. Voorbeeld\r\r\r", draft.Content.Text);
    }

    /// <summary>With a signature above it and without, and whatever a person put between the two.</summary>
    [Theory]
    [InlineData("The first text.||J. Voorbeeld||", "The second.||J. Voorbeeld||")]
    [InlineData("The first text.||J. Voorbeeld|", "The second.||J. Voorbeeld|")]
    [InlineData("J. Voorbeeld||", "The second.||J. Voorbeeld||")]
    [InlineData("The first text.||", "The second.||")]
    public void AnUpdateOfASavedReply_KeepsItsSignatureAndTheQuote(string draft, string updated)
    {
        FakeWordDocument reply = FakeWordDocument.Draft(draft + Quoted);

        Assert.True(UnmarkedQuote.MarkFromItsHeader(reply));
        Assert.Equal(draft.Contains("Voorbeeld", StringComparison.Ordinal), UnmarkedSignature.Mark(reply, Signatures));
        Write(reply, "The second.");

        Assert.Equal((updated + Quoted).Replace('|', '\r') + "\r", reply.Content.Text);
    }

    [Fact]
    public void ASavedDraftsSignature_IsMarkedAtItsEnd_AndAMarkedOneIsLeftAlone()
    {
        // A link above it, and one in it, take positions their text does not show.
        FakeWordDocument draft = FakeWordDocument.Draft("See {L https://www.example.com/ the page}.||Met vriendelijke groet,|J. Voorbeeld|{L https://www.example.com/ www.example.com}|");

        Assert.True(UnmarkedSignature.Mark(draft, Signatures));
        Assert.Equal("Met vriendelijke groet,\rJ. Voorbeeld\rwww.example.com", ComposeDocument.ReadSignatureText(draft));
        Assert.Equal("See the page.", ComposeDocument.ReadDraftText(draft));
        string marked = draft.Everything;
        Assert.False(UnmarkedSignature.Mark(draft, Signatures));
        Assert.Equal(marked, draft.Everything);
    }

    private static void Write(FakeWordDocument draft, string text) =>
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, text, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true));
}
