// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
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
    /// A signature file that holds a first name alone, and a mail somebody ended with that name: it is his text, and an update
    /// that took it for the signature left it standing below the new text.
    /// </summary>
    [Fact]
    public void AFirstNameAtTheEnd_IsTextOfTheMail()
    {
        string[] known = { DraftCharacters.Of("Jan"), DraftCharacters.Of("Kind regards, Jan") };

        Assert.Null(UnmarkedSignature.Find("On Monday.\r\rJan\r", 16, known));
        Assert.Equal((12, 29), UnmarkedSignature.Find("On Monday.\r\rKind regards,\rJan\r", 30, known));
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

        Assert.True(UnmarkedSignature.Mark(draft, () => new[] { known }));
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
        Assert.Equal(draft.Contains("Voorbeeld", StringComparison.Ordinal), UnmarkedSignature.Mark(reply, () => Signatures));
        Write(reply, "The second.");

        Assert.Equal((updated + Quoted).Replace('|', '\r') + "\r", reply.Content.Text);
    }

    [Fact]
    public void ASavedDraftsSignature_IsMarkedAtItsEnd_AndAMarkedOneIsLeftAlone()
    {
        // A link above it, and one in it, take positions their text does not show.
        FakeWordDocument draft = FakeWordDocument.Draft("See {L https://www.example.com/ the page}.||Met vriendelijke groet,|J. Voorbeeld|{L https://www.example.com/ www.example.com}|");

        Assert.True(UnmarkedSignature.Mark(draft, () => Signatures));
        Assert.Equal("Met vriendelijke groet,\rJ. Voorbeeld\rwww.example.com", ComposeDocument.ReadSignatureText(draft));
        Assert.Equal("See [the page](https://www.example.com/).", ComposeDocument.ReadDraftText(draft));
        string marked = draft.Everything;
        Assert.False(UnmarkedSignature.Mark(draft, () => Signatures));
        Assert.Equal(marked, draft.Everything);
    }

    /// <summary>
    /// A signature with an RTF file and no other, which Outlook puts in a mail as any other: until 2026-12-29 nothing in a
    /// draft was known by it. One with nothing to read, a picture alone, is left out.
    /// </summary>
    [Fact]
    public void ASignatureThatIsOnlyAnRtf_IsKnownToo()
    {
        using var folder = new TempSignatureFolder();
        folder.Write("Rtf.rtf", @"{\rtf1\ansi{\fonttbl{\f0 Calibri;}}\f0 Met vriendelijke groet,\par Jos\'e9 Voorbeeld\par "
            + @"{\field{\*\fldinst HYPERLINK ""http://www.example.com/""}{\fldrslt www.example.com}}\par}", Encoding.ASCII);
        folder.Write("Text.txt", "Kind regards\r\nwww.example.com <http://www.example.com/>\r\n", Encoding.UTF8);
        folder.Write("Page.htm", "<p>Caf&eacute;</p>", Encoding.ASCII);
        folder.Write("Picture.rtf", @"{\rtf1\ansi{\pict\pngblip 89504e47}\par}", Encoding.ASCII);

        IReadOnlyCollection<string> known = UnmarkedSignature.CharactersOf(SignatureCatalog.ListSignatures(folder.Directory));

        Assert.Equal(
            new[] { "CAF\u00C9", "KINDREGARDSWWWEXAMPLECOM", "METVRIENDELIJKEGROETJOS\u00C9VOORBEELDWWWEXAMPLECOM" },
            known.Order(StringComparer.Ordinal));
        const string draft = "On Monday.\r\rMet vriendelijke groet,\rJos\u00E9 Voorbeeld\rwww.example.com\r";
        Assert.Equal((12, draft.Length - 1), UnmarkedSignature.Find(draft, draft.Length, known));
    }

    private static void Write(FakeWordDocument draft, string text) =>
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, text, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true));
}
