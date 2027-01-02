// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A saved draft in a format that stores no mark for its signature: the signature is known by its words
/// (<see cref="UnmarkedSignature"/>). Otherwise a new text would take its place, and a new signature would come in
/// beside it. Where it stands is decided from the text alone; that a write then leaves it is shown on a
/// <see cref="FakeWordDocument"/>, and in Outlook by <c>T2/LivePlainTextDraftTests</c>.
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
    /// A signature that is only a first name, and a mail that ends with that name: the name is text of the mail. Taken
    /// for the signature it would stay below the new text.
    /// </summary>
    [Fact]
    public void AFirstNameAtTheEnd_IsTextOfTheMail()
    {
        string[] known = { DraftCharacters.Of("Jan"), DraftCharacters.Of("Kind regards, Jan") };

        Assert.Null(UnmarkedSignature.Find("On Monday.\r\rJan\r", 16, known));
        Assert.Equal((12, 29), UnmarkedSignature.Find("On Monday.\r\rKind regards,\rJan\r", 30, known));
    }

    /// <summary>
    /// A signature with a picture, in a draft as Outlook sends it in plain text: empty lines are all that is left of
    /// the picture.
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

    /// <summary>With a signature above the quote and without, and whatever a person put between the two.</summary>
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
        // A link above it and one in it take positions that their text does not show.
        FakeWordDocument draft = FakeWordDocument.Draft("See {L https://www.example.com/ the page}.||Met vriendelijke groet,|J. Voorbeeld|{L https://www.example.com/ www.example.com}|");

        Assert.True(UnmarkedSignature.Mark(draft, () => Signatures));
        Assert.Equal("Met vriendelijke groet,\rJ. Voorbeeld\rwww.example.com", ComposeDocument.ReadSignatureText(draft));
        Assert.Equal("See [the page](https://www.example.com/).", ComposeDocument.ReadDraftText(draft));
        string marked = draft.Everything;
        Assert.False(UnmarkedSignature.Mark(draft, () => Signatures));
        Assert.Equal(marked, draft.Everything);
    }

    /// <summary>
    /// Outlook puts a signature that only has an RTF file in a mail like any other. One with nothing to read, a picture
    /// alone, is left out.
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

    /// <summary>
    /// Outlook puts the file in a mail that is for its format, and a person or Word can give the files different words. So a
    /// signature is known by each of them, also when one cannot be read.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ASignatureWhoseFilesSayDifferentThings_IsKnownByEach(bool oneIsHeld)
    {
        using var folder = new TempSignatureFolder();
        string html = folder.Write("Team.htm", "<p>Online team</p>", Encoding.ASCII);
        folder.Write("Team.txt", "Plain team\r\n", Encoding.ASCII);
        folder.Write("Team.rtf", @"{\rtf1\ansi Rich team\par}", Encoding.ASCII);
        IReadOnlyList<SignatureInfo> installed = SignatureCatalog.ListSignatures(folder.Directory);

        using (oneIsHeld ? File.Open(html, FileMode.Open, FileAccess.Read, FileShare.None) : null)
        {
            Assert.Equal(
                oneIsHeld ? new[] { "PLAINTEAM", "RICHTEAM" } : new[] { "ONLINETEAM", "PLAINTEAM", "RICHTEAM" },
                UnmarkedSignature.CharactersOf(installed).Order(StringComparer.Ordinal));

            FakeWordDocument draft = FakeWordDocument.Draft("On Monday.||Plain team|");
            Assert.True(UnmarkedSignature.Mark(draft, () => UnmarkedSignature.CharactersOf(installed)));
            Write(draft, "The second.");
            Assert.Equal("The second.\r\rPlain team\r\r", draft.Content.Text);
        }
    }

    private static void Write(FakeWordDocument draft, string text) =>
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, text, DraftTextLayout.LineBreaks));
}
