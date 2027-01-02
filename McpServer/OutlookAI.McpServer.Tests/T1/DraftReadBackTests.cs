// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.StoredBodyTests;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The comparison every saved draft goes through (<see cref="DraftReadBack"/>). It must stay silent about what Word does to a
/// text it stores (line breaks, spaces, tags, list marks) and speak up when a part of what was asked is not there. The stored
/// bodies here have the shape Word stores; the words are made up.
/// </summary>
public sealed class DraftReadBackTests
{
    private const string QuoteText = "From: A. Sender Subject: The question Could you say when?";

    // ------------------------------------------------------------------ what is right stays silent

    [Fact]
    public void ADraftAsWordStoresIt_IsWhatWasAsked()
    {
        string stored = Head + "<body lang=NL style='word-wrap:break-word'><div class=WordSection1>"
            + "<p class=MsoNormal>Dear&nbsp;Mr. Example,<br>\r\n<br>\r\nIt is <b>ready</b> at 5&nbsp;&#8364; a\r\npiece &amp; more.<o:p></o:p></p>"
            + SignatureAnchor + QuoteAnchor + "</div></body></html>";

        Assert.Empty(Compare(
            "Dear Mr. Example,\n\nIt is ready at 5 \u20AC a piece & more.", stored, signature: true, quote: QuoteText));
    }

    [Fact]
    public void AListAndATable_AreCompared_WithoutTheMarksWordWritesOut()
    {
        string stored = Head + "<body><p class=MsoListParagraph style='mso-list:l0 level1 lfo1'>"
            + "<![if !supportLists]><span style='mso-list:Ignore'>1.<span style='font:7.0pt \"Times New Roman\"'>&nbsp;&nbsp; </span></span><![endif]>First</p>"
            + "<p class=MsoListParagraph><![if !supportLists]><span style='mso-list:Ignore'>2.</span><![endif]>Second</p>"
            + "<table><tr><td><p>a</p></td><td><p>b</p></td></tr></table></body>";
        string asked = "<ol><li>First</li><li>Second</li></ol><table><tr><td>a</td><td>b</td></tr></table>";

        Assert.Empty(DraftReadBack.Differences(
            new DraftExpectation { Text = DraftCharacters.OfHtml(asked) },
            new StoredDraft { Html = stored }));
    }

    [Fact]
    public void TheSameLettersInAnotherOrder_Pass()
    {
        // Word may store a table's caption on the other side of it.
        Assert.Empty(Compare("Caption cell", "<body><p>cell</p><p>Caption</p></body>"));
    }

    [Fact]
    public void APlainTextDraft_HasNoMarkers_AndIsReadByItsText()
    {
        string quote = "-----Original Message-----\r\nFrom: A. Sender\r\nSent: Monday\r\n\r\nCould you say when?\r\n";
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.Of("On Monday."),
            Quote = DraftCharacters.Of(quote),
        };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Monday.\r\n\r\n" + quote }));

        asked.Signature = true;
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Monday.\r\n\r\nJ. Voorbeeld\r\n\r\n" + quote }));
    }

    /// <summary>What Outlook adds when it gives a text without HTML: a link's address, a list's marks, a file's place.</summary>
    [Theory]
    [InlineData("See the page <https://www.example.com/a_b> today.\r\n1.\tFirst\r\n2.\tSecond\r\n")]
    [InlineData("See the page <https://www.example.com/a_b> today.\r\n1.  First\r\n2.  Second\r\n << File: plan.pdf >> \r\n")]
    [InlineData("See the page today.\r\no\tFirst\r\no\tSecond\r\n")]
    [InlineData("See the page today.\r\nFirst\r\nSecond\r\n")]
    public void WhatOutlookAddsToAPlainText_IsNoDifference(string stored)
    {
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.OfHtml("<p>See <a href=\"https://www.example.com/a_b\">the page</a> today.</p><ol><li>First</li><li>Second</li></ol>"),
        };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace("Second", "Secqond", StringComparison.Ordinal) }));
        asked.Quote = "QUOTED";
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored + "Quoted" }));
    }

    [Fact]
    public void WhatThePersonAskedForHimself_IsNotTakenForWhatOutlookAdds()
    {
        const string text = "1.\tSee <https://www.example.com/> and <<name>>";
        DraftExpectation asked = new() { Text = DraftCharacters.Of(text) };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = text + "\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "1.\tSee and\r\n" }));
    }

    [Fact]
    public void AListBesideATable_IsNoDifference_AndTheFirstCellIsStillLookedFor()
    {
        // The first cell of a row stands before a tab, as the number of a list does.
        const string stored = "Overzicht\r\nNaam\tAantal\r\nPeer\t3\r\n\r\n1.\tEen\r\n2.\tTwee\r\n";
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.OfHtml("<p>Overzicht</p><table><tr><td>Naam</td><td>Aantal</td></tr><tr><td>Peer</td><td>3</td></tr></table><ol><li>Een</li><li>Twee</li></ol>"),
        };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace("Naam", string.Empty, StringComparison.Ordinal) }));

        // A number the agent wrote itself in a cell, beside a list whose numbers it did not write.
        asked.Text = DraftCharacters.OfHtml("<table><tr><td>1.</td><td>Peer</td></tr></table><ol><li>Een</li></ol>");
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = "1.\tPeer\r\n\r\n1.\tEen\r\n" }));
        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "2.\tPeer\r\n\r\n1.\tEen\r\n" }));
    }

    /// <summary>
    /// With Office LTSC 2024 a plain-text draft has one space behind a list's number where a rich-text one has a tab, and each
    /// cell of a table on a line of its own.
    /// </summary>
    [Fact]
    public void AListInAPlainTextDraft_HasOneSpaceBehindItsNumber_WhichIsNoDifference()
    {
        const string stored = "See the page.\r\nNaam\rAantal\rPeer\r3\r1. Een\r\n2. Twee\r\n\u2022 Drie\r\n\u00A0\r\nMet vriendelijke groet,\r\nJ. Voorbeeld\r\n\r\n"
            + "-----Original Message-----\r\nFrom: A. Sender\r\n\r\nCould you say when?";
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.OfHtml("<p>See <a href=\"https://www.example.com/a_b\">the page</a>.</p><table><tr><td>Naam</td><td>Aantal</td></tr>"
                + "<tr><td>Peer</td><td>3</td></tr></table><ol><li>Een</li><li>Twee</li></ol><ul><li>Drie</li></ul>"),
            SignatureText = "Met vriendelijke groet,\rJ. Voorbeeld",
            Quote = "-----Original Message-----\rFrom: A. Sender\r\rCould you say when?",
        };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored }));
        foreach ((string was, string became) in new[] { ("2. Twee", "2. "), ("2. Twee", "22 Twee"), ("1. Een", "Dhr. Een") })
        {
            Assert.Equal(
                new[] { "text" },
                DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace(was, became, StringComparison.Ordinal) }));
        }
    }

    /// <summary>
    /// Word gives the smiley it makes of ":)" as a letter of a symbol font, and the text Outlook stores of a rich-text draft has
    /// ":)" there (Office LTSC 2024).
    /// </summary>
    [Fact]
    public void ASmileyInTheQuotedMail_IsNoDifference()
    {
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.Of("On Monday."),
            Quote = "_____\vFrom: A. Sender \vSubject: when\r\rCould you say when? \uF04A\rThank you.\r",
        };
        const string stored = "On Monday.\r\n\r\n_____\r\nFrom: A. Sender \r\nSubject: when\r\n\r\nCould you say when? :)\r\nThank you.\r\n";

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored }));
        Assert.Equal(
            new[] { "quoted mail" },
            DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace("when? :)", ":)", StringComparison.Ordinal) }));

        // Stored as HTML it is the letter with that place in the font.
        Assert.Empty(DraftReadBack.Differences(
            new DraftExpectation { KeptText = "Yes. \uF04A" }, new StoredDraft { Html = "<body><p>Yes. <span style='font-family:Wingdings'>J</span></p></body>" }));
    }

    /// <summary>In rich text Outlook writes an attached file's place into the text, wherever it put it.</summary>
    [Theory]
    [InlineData("On Monday.\r\n\r\nFrom: A. Sender\r\n\r\nCould you say when?\r\n << File: plan 2.pdf >> ")]
    [InlineData(" << File: plan 2.pdf >> On Monday.\r\n\r\nFrom: A. Sender\r\n\r\nCould you say when?\r\n")]
    [InlineData("On Monday.\r\n << File: plan 2.pdf >>  << File: b.txt >> \r\nFrom: A. Sender\r\n\r\nCould you say << File: old.doc >> when?\r\n")]
    public void AFilesPlaceInARichTextReply_IsNoDifference(string stored)
    {
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.Of("On Monday."),
            Quote = "From: A. Sender\r\n\r\nCould you say << File: old.doc >> when?",
        };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored }));
        Assert.Equal(
            new[] { "quoted mail" },
            DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace("when?", "wh", StringComparison.Ordinal) }));
        Assert.Equal(
            new[] { "text" },
            DraftReadBack.Differences(asked, new StoredDraft { PlainText = stored.Replace("From:", "asdf From:", StringComparison.Ordinal) }));
    }

    [Fact]
    public void WhatWasNotAsked_IsNotChecked()
    {
        Assert.Empty(DraftReadBack.Differences(new DraftExpectation(), new StoredDraft { Html = "<body>anything</body>", Attachments = 3 }));
        Assert.Empty(DraftReadBack.Differences(
            new DraftExpectation { Recipients = new int?[] { 1, 0, 0 }, Attachments = 1, Files = 1 },
            new StoredDraft { Html = string.Empty, Recipients = null, Attachments = null }));

        // A kind of which the number was not known before is no reason to look at another.
        Assert.Empty(DraftReadBack.Differences(
            new DraftExpectation { Recipients = new int?[] { 1, null, 0 } }, new StoredDraft { Recipients = new[] { 1, 4, 0 } }));
    }

    // ------------------------------------------------------------------ what is wrong is named

    [Theory]
    [InlineData("<body><p>&nbsp;</p></body>")] // the edit was not kept at all
    [InlineData("<body><p>It is rea</p></body>")] // half of it
    [InlineData("<body><p>It was ready yesterday.</p></body>")] // the text from before
    [InlineData("<body><p>It is rxxeady today.</p></body>")] // keys that landed in it
    [InlineData("<body><p>It is ready today.</p><p>It was ready yesterday.</p></body>")] // the new one above the old one
    public void ATextThatIsNotTheAskedOne_IsNamed(string stored)
    {
        Assert.Equal(new[] { "text" }, Compare("It is ready today.", stored));
        Assert.Equal(
            new[] { "text" },
            Compare("It is ready today.", stored.Replace("</body>", SignatureAnchor + "</body>", StringComparison.Ordinal), signature: true));
    }

    [Fact]
    public void AMissingSignature_AndAMissingQuote_AreNamed()
    {
        Assert.Equal(new[] { "signature" }, Compare("Yes.", "<body><p>Yes.</p>" + QuoteAnchor + "</body>", signature: true, quote: QuoteText));
        Assert.Equal(new[] { "quoted mail" }, Compare("Yes.", "<body><p>Yes.</p>" + SignatureAnchor + "</body>", signature: true, quote: QuoteText));
        Assert.Equal(new[] { "quoted mail" }, Compare("Yes.", "<body><p>Yes.</p></body>", quote: QuoteText));

        // The mark of a signature inside the quoted mail is its sender's, who wrote it in Outlook too.
        Assert.Equal(new[] { "signature" }, Compare("Yes.", "<body><p>Yes.</p>" + QuoteAnchor + SignatureAnchor + "</body>", signature: true, quote: QuoteText));

        // Word always stores its marker over a signature in HTML, so its words are not needed to know that it is gone.
        Assert.Equal(new[] { "signature" }, Compare("Yes.", "<body><p>Yes.</p></body>", signature: true));
        Assert.Equal(new[] { "signature", "quoted mail" }, Compare("Yes.", "<body><p>Yes.</p></body>", signature: true, quote: QuoteText));
    }

    [Fact]
    public void APlainReplyThatLostItsQuote_IsNamed()
    {
        // In plain text no marker stands over the quoted mail: its words alone show that it is gone.
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.Of("On Monday."),
            Quote = DraftCharacters.Of("From: A. Sender\r\n\r\nCould you say when?"),
        };

        Assert.Equal(new[] { "quoted mail" }, DraftReadBack.Differences(asked, new StoredDraft { PlainText = "On Monday.\r\n" }));
    }

    [Fact]
    public void KeysBetweenTheTextAndTheQuoteOfAPlainReply_AreNamed()
    {
        DraftExpectation asked = new()
        {
            Text = DraftCharacters.Of("On Monday."),
            Quote = DraftCharacters.Of("From: A. Sender\r\n\r\nCould you say when?"),
        };

        Assert.Equal(new[] { "text" }, DraftReadBack.Differences(
            asked, new StoredDraft { PlainText = "On Monday.\r\nasdf\r\nFrom: A. Sender\r\n\r\nCould you say when?" }));
    }

    [Fact]
    public void Subject_Recipients_AndAttachments_AreNamed()
    {
        DraftExpectation asked = new() { Subject = "The answer", Recipients = new int?[] { 1, 1, 0 }, Attachments = 2 };

        Assert.Equal(
            new[] { "subject", "recipients", "attachments" },
            DraftReadBack.Differences(asked, new StoredDraft { Subject = "The", Recipients = new[] { 2, 1, 0 }, Attachments = 1 }));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { Subject = " The answer ", Recipients = new[] { 1, 1, 0 }, Attachments = 2 }));

        // A refused file, while the signature's picture makes up the number.
        asked.RefusedFiles = new[] { "offer.pdf" };
        Assert.Equal(new[] { "attachments" }, DraftReadBack.Differences(asked, new StoredDraft { Subject = "The answer", Recipients = new[] { 1, 1, 0 }, Attachments = 3 }));
    }

    /// <summary>
    /// One that was to go can be there still, a blind copy among them. So where others took its place, a draft that does not say
    /// whom it goes to is not known to be right.
    /// </summary>
    [Fact]
    public void RecipientsThatWereReplaced_AreNamed_WhenTheDraftDoesNotSayWhomItGoesTo()
    {
        DraftExpectation asked = new() { Recipients = new int?[] { null, null, 1 }, RecipientsReplaced = true };

        Assert.Equal(new[] { "recipients" }, DraftReadBack.Differences(asked, new StoredDraft { Recipients = null }));
        Assert.Equal(new[] { "recipients" }, DraftReadBack.Differences(asked, new StoredDraft { Recipients = new[] { 2, 0, 2 } }));
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { Recipients = new[] { 2, 0, 1 } }));
    }

    [Theory]
    [InlineData(2, true, "")]
    [InlineData(1, true, "importance")]
    [InlineData(2, false, "read receipt")]
    [InlineData(null, null, "importance, read receipt")]
    public void TheImportanceAndTheReadReceiptThatWereAskedFor_AreLookedFor(int? importance, bool? receipt, string different)
    {
        StoredDraft stored = new() { Importance = importance, ReadReceipt = receipt };

        Assert.Equal(different, string.Join(", ", DraftReadBack.Differences(new DraftExpectation { Importance = 2, ReadReceipt = true }, stored)));
        Assert.Empty(DraftReadBack.Differences(new DraftExpectation(), stored));
    }

    /// <summary>
    /// The number of attachments of a forwarded mail says nothing for certain: Outlook names the pictures in its text anew, and can
    /// keep one where there were two. So the files are counted by themselves, and a picture makes up for none of them.
    /// </summary>
    [Fact]
    public void AFileThatIsMissingBesideThePicturesOfTheText_IsNamed()
    {
        string[] names = { "offer.pdf", "plan.docx", "image001.png", "photo.jpg", "a name without an ending", "oledata.mso" };
        Assert.Equal(2, DraftBefore.FilesIn(names));

        DraftExpectation asked = new() { Attachments = 1, Files = DraftBefore.FilesIn(names) + 1 };
        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { Attachments = 5, Files = 3 }));
        Assert.Equal(new[] { "attachments" }, DraftReadBack.Differences(asked, new StoredDraft { Attachments = 7, Files = 2 }));
    }

    /// <summary>A table's caption may come first or last in a text. A subject has no table, so 132 is not 123.</summary>
    [Theory]
    [InlineData("Invoice 123", "Invoice 132", false)]
    [InlineData("Invoice 123", "Invoice  123 ", true)]
    public void ASubject_IsComparedInItsOwnOrder(string asked, string stored, bool same) =>
        Assert.Equal(same ? Array.Empty<string>() : new[] { "subject" },
            DraftReadBack.Differences(new DraftExpectation { Subject = asked }, new StoredDraft { Subject = stored }));

    // ------------------------------------------------------------------ an update, which has to leave the rest

    private const string OwnHtml = "<body><p>Mine</p>";

    /// <summary>
    /// The person has the draft open: their signature and quoted mail are looked for as in any other, and so is what they typed
    /// there when the update brings no text of its own.
    /// </summary>
    [Fact]
    public void AnUpdateOfADraftOpenOnScreen_HasToLeaveWhatIsInTheWindow()
    {
        DraftBefore before = Html(OwnHtml + "</body>");
        DraftAsOpened opened = new(onScreen: true, "Mine\rand typed\r", "Met vriendelijke groet,\rJ. Voorbeeld", "\r", QuoteText);

        DraftExpectation asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, opened);
        Assert.Empty(Stored(asked, "<body><p>New</p>" + SignatureAnchor + QuoteAnchor + "</body>"));
        Assert.Equal(new[] { "signature" }, Stored(asked, "<body><p>New</p>" + QuoteAnchor + "</body>"));
        Assert.Equal(new[] { "quoted mail" }, Stored(asked, "<body><p>New</p>" + SignatureAnchor + "</body>"));

        // The signature alone. Word gives the text of a text box to nobody who asks for the document's, so more may stand there.
        asked = DraftExpectation.OfAnUpdate(newText: null, signaturePutIn: true, signatureTakenOut: false, before, opened);
        Assert.Empty(Stored(asked, "<body><p>Mine</p><p>and typed</p>" + SignatureAnchor + QuoteAnchor + "</body>"));
        Assert.Empty(Stored(asked, "<body><p>Mine</p><div>a box</div><p>and typed</p>" + SignatureAnchor + QuoteAnchor + "</body>"));
        Assert.Equal(new[] { "text" }, Stored(asked, OwnHtml + SignatureAnchor + QuoteAnchor + "</body>"));

        // What the person took out is not missed.
        opened = new(onScreen: true, "Mine", signature: null, string.Empty, quote: null);
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, Html(OwnHtml + SignatureAnchor + QuoteAnchor + "</body>"), opened);
        Assert.Empty(Stored(asked, "<body><p>New</p></body>"));
    }

    [Fact]
    public void AnUpdateOfAHiddenDraft_HasToLeaveItsOwnText_ToTheLetter()
    {
        DraftBefore before = Html(OwnHtml + SignatureAnchor + QuoteAnchor + "</body>");
        DraftAsOpened opened = new(onScreen: false, "Mine\r", "/", "\r", QuoteText);

        DraftExpectation asked = DraftExpectation.OfAnUpdate(newText: null, signaturePutIn: true, signatureTakenOut: false, before, opened);
        Assert.Empty(Stored(asked, OwnHtml + SignatureAnchor + QuoteAnchor + "</body>"));
        Assert.Equal(new[] { "text" }, Stored(asked, OwnHtml + "<p>asdf</p>" + SignatureAnchor + QuoteAnchor + "</body>"));

        // A signature that is a picture alone - "/" to Word - has to stay as well, and one with nothing in it cannot.
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, opened);
        Assert.Equal(new[] { "signature" }, Stored(asked, "<body><p>New</p>" + QuoteAnchor + "</body>"));
        opened = new(onScreen: false, "Mine\r", "\r", string.Empty, QuoteText);
        asked = DraftExpectation.OfAnUpdate("NEW", signaturePutIn: false, signatureTakenOut: false, before, opened);
        Assert.Empty(Stored(asked, "<body><p>New</p>" + QuoteAnchor + "</body>"));
    }

    [Fact]
    public void WhenTheSignatureIsTakenOut_WhatStoodBelowIt_IsTheDraftsOwnText()
    {
        DraftBefore before = Html(OwnHtml + SignatureAnchor + "<p>P.S. Bye</p></body>");
        DraftAsOpened opened = new(onScreen: false, "Mine\r", "J. Voorbeeld", "\rP.S. Bye\r", quote: null);

        DraftExpectation asked = DraftExpectation.OfAnUpdate(newText: null, signaturePutIn: false, signatureTakenOut: true, before, opened);
        Assert.Empty(Stored(asked, OwnHtml + "<p>P.S. Bye</p></body>"));
        Assert.Equal(new[] { "text" }, Stored(asked, OwnHtml + "</body>"));
    }

    private static DraftBefore Html(string html) => new(null, "S", html, plainText: null, format: 2, Array.Empty<string>());

    private static IReadOnlyList<string> Stored(DraftExpectation asked, string html) => DraftReadBack.Differences(asked, new StoredDraft { Html = html });

    // ------------------------------------------------------------------ what the caller is told

    [Fact]
    public void ACreatedDraftThatIsNotRight_IsAnError_WhoseDraftCanBeFound()
    {
        OperationOutcomeException? error = DraftNotAsAsked.OfACreatedDraft(
            "reply_draft", ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, "text, recipients"), "00AB") as OperationOutcomeException;

        Assert.NotNull(error);
        Assert.Equal(MutationOutcome.Applied, error!.Outcome);
        Assert.Contains("NOT WHAT WAS ASKED", error.Message, StringComparison.Ordinal);
        Assert.Contains("What differs: text, recipients.", error.Message, StringComparison.Ordinal);
        Assert.Contains("entryId 00AB", error.Message, StringComparison.Ordinal);
        Assert.Contains("was not opened", error.Message, StringComparison.Ordinal);
        Assert.Contains("discard_draft", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AChangedDraftThatIsNotRight_IsARefusal_ThatSaysTheDraftWasChanged()
    {
        DraftRefusedException? error = DraftNotAsAsked.OfAnUpdatedDraft(ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, "quoted mail"), "00AB");

        Assert.NotNull(error);
        Assert.Equal("draft_not_as_asked", error!.Reason);
        Assert.Contains("What differs: quoted mail.", error.Message, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Applied, error.Answer.Outcome);
        Assert.DoesNotContain("Nothing was changed", error.Answer.Advice, StringComparison.Ordinal);

        // The body and the recipients are replaced and a file is added: the whole call again would put each file on the draft twice.
        Assert.Contains("the files this call attached are on the draft already", error.Message, StringComparison.Ordinal);
    }

    /// <summary>
    /// Another text in a draft on the screen can be what the person typed there during the change, and the same body again
    /// would throw it away: only then the person is asked first. The log says which parts differ and nothing else, so not that
    /// somebody typed.
    /// </summary>
    [Theory]
    [InlineData(true, "text", true)]
    [InlineData(true, "text, recipients", true)]
    [InlineData(true, "quoted mail, subject, recipients, attachments", false)]
    [InlineData(false, "text, recipients", false)]
    [InlineData(false, "signature", false)]
    public void AnotherTextInADraftOnTheScreen_MayBeThePersons_SoTheyAreAskedFirst(bool onScreen, string parts, bool askedFirst)
    {
        // As it travels: from what the open document said, through the token of the COM host, to the answer.
        DraftExpectation asked = DraftExpectation.OfAnUpdate(
            "NEW", signaturePutIn: false, signatureTakenOut: false, Html(OwnHtml + "</body>"),
            new DraftAsOpened(onScreen, "Mine\r", signature: null, string.Empty, quote: null));
        string error = ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, DraftReadBack.Write(parts.Split(", "), asked));
        string entryId = Guid.NewGuid().ToString("N").ToUpperInvariant();

        string message = DraftNotAsAsked.OfAnUpdatedDraft(error, entryId)!.Message;

        Assert.Equal(
            "The draft was changed and saved, but reading it back showed that it is NOT WHAT WAS ASKED. What differs: " + parts + ". "
            + (askedFirst
                ? "The user has the draft open on the screen, so the text may differ by what they typed there during the change. Read it, "
                    + "and ask the user before you replace the text with body or body_html. Repeat update_draft without those for what "
                    + "else is missing or wrong; the lists of recipients are replaced whole"
                : "Read it, then repeat update_draft with what is missing or wrong; the body and the lists of recipients are replaced whole")
            + ", so giving those again doubles nothing. Attachments are not: the files this call attached are on the draft already, so "
            + "give only those it does not have. Ask the user before trying a third time.",
            message);
        string logged = Assert.Single(AuditLines.Of(entryId));
        Assert.Contains(" op=update_draft_refused ", logged, StringComparison.Ordinal);
        Assert.Contains(" reason=\"draft_not_as_asked\" differs=\"" + parts + "\" pid=", logged, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WhatTheComHostSays_ComesApartAgain(bool onScreen)
    {
        string[] files = { "offer.pdf", "open" };
        (string parts, bool open, IReadOnlyList<string> refused) = DraftReadBack.NamesOf(
            DraftReadBack.Write(new[] { "text", "attachments" }, new DraftExpectation { OnScreen = onScreen, RefusedFiles = files }));

        Assert.Equal("text, attachments", parts);
        Assert.Equal(onScreen, open);
        Assert.Equal(files, refused);
    }

    /// <summary>A file that the draft had and that is gone after the update is missed; a picture of the old text is not.</summary>
    [Theory]
    [InlineData("terms.pdf;image001.png", "image001.png", 1)]
    [InlineData("terms.pdf;notes.txt", "", 2)]
    [InlineData("terms.pdf;logo.png", "terms.pdf;image001.png", 0)]
    [InlineData("terms.pdf;image001.png;image002.png;oledata.mso", "terms.pdf;image001.png", 0)]
    [InlineData("terms.pdf", "terms.pdf;image001.png", 0)]
    [InlineData("terms.pdf", null, 0)]
    public void AFileTheDraftHad_IsMissedWhenItIsGone_AndAPictureOfTheTextIsNot(string had, string? has, int lost)
    {
        static FakeOutlookList Files(string names) => FakeOutlookList.Of(
            names.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(n => (object)new NamedFile(n)).ToArray());
        DraftBefore before = DraftBefore.Read(new FakeOutlookItem { Attachments = Files(had) });
        FakeOutlookItem now = new() { Attachments = has == null ? Files(had).Refusing(0) : Files(has) };

        Assert.Equal(lost, before.FilesLostIn(OutlookComSession.AttachmentFileNames(now)));
    }

    /// <summary>Public, because the code that reads it binds late.</summary>
    public sealed record NamedFile(string FileName);

    [Theory]
    [InlineData(null)]
    [InlineData("NoWordEditor:COMException 0x80004005")]
    [InlineData("COMException 0x800706BA")]
    public void AnyOtherFailure_IsLeftToTheMessagesThatWereThere(string? comError)
    {
        Assert.Null(DraftNotAsAsked.OfACreatedDraft("new_draft", comError, "00AB"));
        Assert.Null(DraftNotAsAsked.OfAnUpdatedDraft(comError, "00AB"));
    }

    private static IReadOnlyList<string> Compare(string text, string storedHtml, bool signature = false, string? quote = null)
    {
        return DraftReadBack.Differences(
            new DraftExpectation { Text = DraftCharacters.Of(text), Signature = signature, Quote = DraftCharacters.Of(quote) },
            new StoredDraft { Html = storedHtml });
    }
}
