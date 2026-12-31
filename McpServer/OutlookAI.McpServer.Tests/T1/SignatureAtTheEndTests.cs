// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A signature put into a mail that has none and quotes nothing (<see cref="ComposeDocument.ApplySignature"/>, on a
/// <see cref="FakeWordDocument"/>). An empty mail is one paragraph, and until 2026-12-28 the signature went into that one:
/// what was typed at the top was then part of the signature's region, and the next signature put in deleted it. That Word
/// takes text typed at a bookmark's start into the bookmark was seen in Outlook; the stand-in does it too.
/// </summary>
public sealed class SignatureAtTheEndTests : IDisposable
{
    private readonly TempSignatureFolder _folder = new TempSignatureFolder();
    private readonly string _english;
    private readonly string _dutch;

    public SignatureAtTheEndTests()
    {
        _english = _folder.Write("EN.htm", "<html><body><p>Kind regards,</p><p>Jane</p></body></html>", Encoding.ASCII);
        _dutch = _folder.Write("NL.htm", "<html><body><p>Met vriendelijke groet,</p><p>Jane</p></body></html>", Encoding.ASCII);
    }

    public void Dispose() => _folder.Dispose();

    [Fact]
    public void InAnEmptyMail_WhatIsTypedAtTheTop_StaysOutOfTheSignature_AndStaysWhenItIsReplaced()
    {
        FakeWordDocument mail = FakeWordDocument.Draft(string.Empty);

        Assert.Equal((true, null), ComposeDocument.ApplySignature(mail, _english));
        Assert.Equal("\rKind regards,\rJane\r\r", mail.Content.Text);

        mail.Range(0, 0).Text = "Dear Alex,";
        Assert.Equal("Dear Alex,", ComposeDocument.ReadDraftText(mail));
        Assert.Equal("Kind regards,\rJane", ComposeDocument.ReadSignatureText(mail));

        Assert.Equal((true, null), ComposeDocument.ApplySignature(mail, _dutch));
        Assert.Equal("Dear Alex,", ComposeDocument.ReadDraftText(mail));
        Assert.Equal("Met vriendelijke groet,\rJane", ComposeDocument.ReadSignatureText(mail));
    }

    [Theory]
    [InlineData("Dear Alex,|See you Friday.")]  // the text ends the mail: the signature does not go on in its line
    [InlineData("Dear Alex,|See you Friday.|")] // a line under it is there already: no other is added
    public void BelowText_TheSignatureStartsOnALineOfItsOwn_AndTextTypedOnStaysText(string draft)
    {
        const string text = "Dear Alex,\rSee you Friday.";
        FakeWordDocument mail = FakeWordDocument.Draft(draft);

        Assert.Equal((true, null), ComposeDocument.ApplySignature(mail, _english));
        Assert.Equal(text + "\rKind regards,\rJane\r\r", mail.Content.Text);

        mail.Range(text.Length, text.Length).Text = " Bye.";
        Assert.Equal(text.Replace('\r', '\n') + " Bye.", ComposeDocument.ReadDraftText(mail));
        Assert.Equal("Kind regards,\rJane", ComposeDocument.ReadSignatureText(mail));
    }

    /// <summary>The mail server puts the signature in first and the text after it: the text takes the empty paragraph's place.</summary>
    [Fact]
    public void ANewDraftsText_TakesTheEmptyParagraphsPlace_SoTheDraftReadsAsItDid()
    {
        FakeWordDocument mail = FakeWordDocument.Draft(string.Empty);

        Assert.Equal((true, null), ComposeDocument.ApplySignature(mail, _english));
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(mail, "Hello\nthere", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true));

        Assert.Equal("Hello\vthere\r\rKind regards,\rJane\r\r", mail.Content.Text);
        Assert.Equal("Kind regards,\rJane", ComposeDocument.ReadSignatureText(mail));
    }
}
