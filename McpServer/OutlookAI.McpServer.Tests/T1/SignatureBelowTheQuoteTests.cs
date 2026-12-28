using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A draft's own text ends where its signature or its quoted mail begins, whichever comes first
/// (<see cref="ComposeDocument.FindDraftEnd"/>; question 223, 2026-12-28). Until then it ran down to the signature wherever
/// that stood, so in a reply whose signature the person had moved to the very bottom a new text took the quoted mail's place.
/// </summary>
public sealed class SignatureBelowTheQuoteTests
{
    [Fact]
    public void ANewText_TakesNothingButTheDraftsOwn()
    {
        PlainDocument document = new("Mine\r\rQuoted\rSig\r");
        document.Marks[ComposeDocument.OriginalBookmark] = (6, 12);
        document.Marks[ComposeDocument.SignatureBookmark] = (13, 16);

        Assert.Equal(6, ComposeDocument.FindDraftEnd(document));
        Assert.Equal("Mine", ComposeDocument.ReadDraftText(document));
        Assert.True(ComposeDocument.WriteDraftText(document, "New.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true).Inserted);
        Assert.Equal("New.\r\rQuoted\rSig\r", document.Text);
        Assert.Equal(("Quoted", "Sig"), (ComposeDocument.ReadThreadText(document), ComposeDocument.ReadSignatureText(document)));
    }

    [Fact]
    public void ASignatureAboveTheQuote_StillEndsTheDraft()
    {
        PlainDocument document = new("Mine\r\rSig\rQuoted\r");
        document.Marks[ComposeDocument.SignatureBookmark] = (6, 9);
        document.Marks[ComposeDocument.OriginalBookmark] = (10, 16);

        Assert.Equal(6, ComposeDocument.FindDraftEnd(document));
        Assert.True(ComposeDocument.WriteDraftText(document, "New.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true).Inserted);
        Assert.Equal("New.\r\rSig\rQuoted\r", document.Text);
    }

    /// <summary>
    /// A write that Word or the disk refuses halfway leaves the marks where they were: a signature that is still there is
    /// still known to be one.
    /// </summary>
    [Fact]
    public void AWriteThatIsRefused_LeavesTheMarksAsTheyWere()
    {
        const string text = "Typed.\r\rJ. Voorbeeld\r";
        PlainDocument document = new(text) { Refuses = () => new COMException("no", unchecked((int)0x800A1759)) };
        document.Marks[ComposeDocument.SignatureBookmark] = (8, 20);

        Assert.False(ComposeDocument.RemoveSignature(document).Ok);
        AssertUntouched();
        Assert.False(ComposeDocument.ApplySignature(document, typeof(SignatureBelowTheQuoteTests).Assembly.Location).Applied);
        AssertUntouched();

        // An HTML body goes to Word through a temporary file, and a full disk is no failure of Word's.
        document.Refuses = () => new IOException("the disk is full");
        (bool inserted, string? error) = ComposeDocument.WriteDraftHtml(document, "<p>New.</p>", replaceToEndWhenNoBoundary: true);
        Assert.Equal((false, nameof(IOException)), (inserted, error));
        AssertUntouched();

        void AssertUntouched()
        {
            Assert.Equal(text, document.Text);
            Assert.Equal((8, 20), Assert.Single(document.Marks).Value);
        }
    }
}
