using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an update finds in a draft's open document before it writes in it (<see cref="DraftAsOpened"/>), beside what the
/// stored draft held (<see cref="DraftBefore"/>; question 223, 2026-12-28): what it has to leave there. On a stand-in for
/// Word's document (<see cref="PlainDocument"/>).
/// </summary>
public sealed class DraftAsOpenedTests
{
    private const string Quote = "-----Original Message-----\r\nFrom: A. Sender <a.sender@example.com> \r\nSent: Monday, 28 December 2026 10:00\r\nTo: B. Reader\r\nSubject: The question\r\n\r\nCould you say when?\r\n";

    private static readonly string[] Signatures = { DraftCharacters.Of("J. Voorbeeld") };

    /// <summary>A signature the person moved below the quoted mail: the draft's own text still ends at the first of the two.</summary>
    [Fact]
    public void ASignatureBelowTheQuote_IsReadAsWhatItIs()
    {
        PlainDocument document = new("Mine\rQuoted\rSig\rmore\r");
        document.Marks[ComposeDocument.OriginalBookmark] = (5, 11);
        document.Marks[ComposeDocument.SignatureBookmark] = (12, 15);

        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: true);

        Assert.Equal(("Mine\r", "Sig", string.Empty, "Quoted"), (opened.Text, opened.Signature, opened.BelowSignature, opened.Quote));
        Assert.Equal((true, "\rSig\rmore\r"), (opened.SignatureBelowQuote, opened.BelowQuote));

        // One in the quoted mail's own mark is no part of the quoted mail.
        document.Marks[ComposeDocument.OriginalBookmark] = (5, 21);
        opened = DraftAsOpened.Read(document, onScreen: true);
        Assert.Equal(("Mine\r", "Sig", "Quoted\r", "Sig\rmore\r"), (opened.Text, opened.Signature, opened.Quote, opened.BelowQuote));
    }

    /// <summary>What the stored draft has and its editor does not show is about to be written over: that is refused before it happens.</summary>
    [Fact]
    public void APartTheEditorDoesNotShow_IsNamed()
    {
        DraftAsOpened all = Opened("Mine\r\nJ. Voorbeeld\r\n" + Quote, onScreen: false);
        DraftAsOpened noSignature = Opened("Mine\r\n" + Quote, onScreen: false);
        DraftAsOpened nothing = Opened("Mine\r\n", onScreen: false);
        const string quoted = "<p><a name=\"_MailOriginal\">Quoted</a></p>";
        const string signature = "<p><a name=\"_MailAutoSig\">Sig</a></p>";
        DraftBefore Stored(string html) => new(null, "S", "<body><p>Mine</p>" + html + "</body>", plainText: null, Signatures);

        Assert.Null(Stored(signature + quoted).NotShownIn(all));
        Assert.Equal("signature", Stored(signature + quoted).NotShownIn(noSignature));
        Assert.Equal("quoted mail", Stored(signature + quoted).NotShownIn(nothing));
        Assert.Equal("signature", Stored(signature).NotShownIn(nothing));
        Assert.Null(Stored(string.Empty).NotShownIn(nothing));

        // The mark of a signature inside the quoted mail is its sender's.
        Assert.Null(Stored(quoted + signature).NotShownIn(noSignature));

        DraftBefore plain = new(null, "S", html: null, "Mine\r\nJ. Voorbeeld\r\n" + Quote, Signatures);
        Assert.Null(plain.NotShownIn(all));
        Assert.Equal("signature", plain.NotShownIn(noSignature));
        Assert.Equal("quoted mail", plain.NotShownIn(nothing));
    }

    /// <summary>What decides whether an update that failed may leave the person's window open.</summary>
    [Fact]
    public void AWindowWhoseTextWasNotTouched_IsStillAsItWas()
    {
        PlainDocument document = new("Typed.\r\rJ. Voorbeeld\r") { Refuses = () => new COMException("no", unchecked((int)0x800A1759)) };
        _ = UnmarkedSignature.Mark(document, Signatures);
        DraftAsOpened opened = DraftAsOpened.Read(document, onScreen: true);

        Assert.True(opened.IsStillIn(document));
        Assert.False(ComposeDocument.RemoveSignature(document).Ok);
        Assert.True(opened.IsStillIn(document));

        document.Refuses = null;
        _ = ComposeDocument.WriteDraftText(document, "New.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true);
        Assert.False(opened.IsStillIn(document));
    }

    private static DraftAsOpened Opened(string text, bool onScreen)
    {
        PlainDocument document = new(text.Replace("\r\n", "\r", StringComparison.Ordinal));
        _ = UnmarkedQuote.MarkFromItsHeader(document);
        _ = UnmarkedSignature.Mark(document, Signatures);
        return DraftAsOpened.Read(document, onScreen);
    }
}
