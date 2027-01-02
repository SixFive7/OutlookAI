// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the pane does with a draft in which Outlook marked no signature or no quoted mail
/// (<see cref="UnmarkedDraft"/>). Without these marks a saved plain-text draft would get a second signature, and the
/// new text of a reply begun on a phone or in a browser would take the place of the mail it quotes. <c>update_draft</c>
/// goes by the same rules. That Outlook stores drafts this way is shown by <c>T2/LivePaneTests</c>.
/// </summary>
public sealed class UnmarkedDraftTests : IDisposable
{
    private const string Quoted = "-----Original Message-----|From: A. Sender <a.sender@example.com>|Sent: Monday, 28 December 2026 10:00|To: B. Reader|Subject: The question||Could you say when?|";

    private readonly TempSignatureFolder _folder = new();

    public void Dispose() => _folder.Dispose();

    private IReadOnlyCollection<string> Installed() => UnmarkedSignature.CharactersOf(SignatureCatalog.ListSignatures(_folder.Directory));

    /// <summary>
    /// A plain-text reply that an AI signed and saved; then a button of the pane, which chooses another signature.
    /// </summary>
    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public void ASecondSignature_TakesThePlaceOfTheFirst_InASavedDraftThatIsNotHtml(int format)
    {
        _folder.Write("English.htm", "<html><body><p>Kind regards,</p><p>J. Voorbeeld</p></body></html>", Encoding.ASCII);
        _folder.Write("Dutch.htm", "<html><body><p>Met vriendelijke groet,</p><p>J. Voorbeeld</p></body></html>", Encoding.ASCII);
        FakeWordDocument reply = FakeWordDocument.Draft("On Monday.||Kind regards,|J. Voorbeeld||" + Quoted);

        UnmarkedDraft.Mark(reply, new StandInDraft { BodyFormat = format }, Installed);

        Assert.Equal("On Monday.", ComposeDocument.ReadDraftText(reply));
        Assert.Equal("Kind regards,\rJ. Voorbeeld", ComposeDocument.ReadSignatureText(reply));
        Assert.Equal((true, null), ComposeDocument.ApplySignature(reply, Path.Combine(_folder.Directory, "Dutch.htm")));
        Assert.DoesNotContain("Kind regards", reply.Content.Text, StringComparison.Ordinal);
        Assert.Equal("Met vriendelijke groet,\rJ. Voorbeeld", ComposeDocument.ReadSignatureText(reply));
        Assert.EndsWith(Quoted.Replace('|', '\r') + "\r", reply.Content.Text, StringComparison.Ordinal);
    }

    /// <summary>
    /// Outlook marks an HTML draft itself, and a mark of ours would be stored in it. An unknown format is not guessed.
    /// </summary>
    [Theory]
    [InlineData(2)]
    [InlineData(0)]
    [InlineData(null)]
    public void AnHtmlDraft_GetsNoMark(int? format)
    {
        FakeWordDocument reply = FakeWordDocument.Draft("On Monday.||" + Quoted);
        string before = reply.Everything;

        UnmarkedDraft.Mark(reply, format == null ? null : new StandInDraft { BodyFormat = format.Value }, () => throw new InvalidOperationException("the signature folder was read"));

        Assert.Equal(before, reply.Everything);
    }

    [Theory]
    [InlineData("<hr><div id=\"divRplyFwdMsg\" dir=\"ltr\">Quoted</div>", true)]
    [InlineData("<div class=\"gmail_quote\">Quoted</div>", true)]
    [InlineData("<blockquote type=\"cite\">Quoted</blockquote>", true)]
    [InlineData("<blockquote style='border:none;border-left:solid #CCCCCC 1.0pt'>Quoted</blockquote>", true)] // Gmail's, once Word wrote it
    [InlineData("<blockquote>Quoted</blockquote>", true, "Antw : The question")]
    [InlineData("<blockquote>Quoted</blockquote>", false, "The question: when?")] // a new mail with a quotation in it
    [InlineData("<blockquote>Quoted</blockquote>", false, null)]
    [InlineData("<p><a name=\"_MailOriginal\">From</a></p><blockquote>Quoted</blockquote>", false)]
    [InlineData("<blockquote type='cite'>Quoted</blockquote>", true, "New figures")]
    [InlineData("<blockquote class=q type = cite>Quoted</blockquote>", true, "New figures")]
    [InlineData("<div title='a > b' class='q gmail_quote'>Quoted</div>", true, "New figures")]
    [InlineData("<p><a href=\"https://example.com/gmail_quote\" title='type=\"cite\"'>Quoted</a></p>", false, "New figures")]
    [InlineData("<p>Quoted</p>", false)] // a new mail, as far as anybody can tell
    [InlineData("<p><a name=\"_MailOriginal\">From</a></p><div class=\"gmail_quote\">Quoted</div>", false)] // a reply of Outlook's, its quoted mail taken out in the window
    public void AnHtmlReplyOfAnotherProgram_IsTold_ByWhatIsStored(string quoted, bool notTold, string? title = "Re: The question")
    {
        FakeWordDocument document = FakeWordDocument.Draft("Mine||Quoted|");
        StandInDraft draft = new() { BodyFormat = 2, EntryID = "A1", Stored = "<html><body><p>Mine</p>" + quoted + "</body></html>", Subject = title };

        Assert.Equal(notTold, UnmarkedDraft.QuoteIsNotTold(document, draft));

        // update_draft decides the same.
        StandInDraft stored = new() { BodyFormat = 2, HTMLBody = draft.Stored, Subject = title };
        Assert.Equal(notTold, OutlookAI.Core.Com.DraftBefore.Read(stored).QuotedByAnotherProgram);

        // A mail that was never saved was begun here, and one that Outlook marked shows where its quoted mail begins.
        Assert.False(UnmarkedDraft.QuoteIsNotTold(document, new StandInDraft { BodyFormat = 2, Stored = draft.Stored }));
        Assert.False(UnmarkedDraft.QuoteIsNotTold(FakeWordDocument.Draft("Mine||", null, "Quoted|"), draft));
        Assert.False(UnmarkedDraft.QuoteIsNotTold(document, null));
    }

    /// <summary>
    /// Outlook did not give the draft as it is stored. One that answers a mail, by its title, is then not written over: the mail it
    /// answers may stand in it unmarked. A new mail is.
    /// </summary>
    [Theory]
    [InlineData("Re: The question", true)]
    [InlineData("Fw: The question", true)]
    [InlineData("The question", false)]
    [InlineData(null, false)]
    public void AReplyWhoseStoredTextDoesNotRead_IsNotTold(string? title, bool notTold)
    {
        FakeWordDocument document = FakeWordDocument.Draft("Mine||Quoted|");

        Assert.Equal(notTold, UnmarkedDraft.QuoteIsNotTold(document, new StandInDraft { BodyFormat = 2, EntryID = "A1", Stored = null, Subject = title }));
    }

    [Theory]
    [InlineData("Mine||On Monday, A. Sender wrote:|> Could you say when?|>|> A.|", true)]
    [InlineData("Mine||" + Quoted, false)] // Outlook's own, which is marked
    [InlineData("Mine||> " + Quoted, false)]
    [InlineData("Mine, for 5 > 3|", false)]
    public void APlainReplyOfAnotherProgram_IsTold_ByTheSignBeforeEachLine(string text, bool notTold)
    {
        FakeWordDocument document = FakeWordDocument.Draft(text);
        StandInDraft draft = new() { BodyFormat = 1 };

        UnmarkedDraft.Mark(document, draft, Array.Empty<string>);

        Assert.Equal(notTold, UnmarkedDraft.QuoteIsNotTold(document, draft));
    }

    /// <summary>
    /// The pane marks a draft each time it takes its document, and refuses before Claude is asked anything.
    /// </summary>
    [Fact]
    public void ThePane_MarksADraft_AndAsksBeforeTheAiIs()
    {
        const string paneType = "TaskPane/AITaskPane";
        string[] pane = SourceText.Lines(SourceText.OfType(paneType));
        string Member(string start) => SourceText.CodeOnly(SourceText.MemberBody(pane, start, "        ", paneType));

        Assert.Contains("UnmarkedDraft.Mark(doc, item)", Member("private object GetWordDocument("), StringComparison.Ordinal);
        Assert.DoesNotContain("UnmarkedQuote.", SourceText.CodeOnly(string.Join('\n', pane)), StringComparison.Ordinal);
        foreach ((string member, string refusal, string ai) in new[]
        {
            ("private async Task ProcessAction(", "UnmarkedDraft.NoNewText", "DraftRound.RunAsync("),
            ("private async Task ProcessSelectSignature(", "UnmarkedDraft.NoSignature", "ClaudeService.SelectSignatureAsync("),
        })
        {
            string body = Member(member);
            int asked = body.IndexOf("UnmarkedDraft.QuoteIsNotTold(doc, item)", StringComparison.Ordinal);
            int said = body.IndexOf(refusal, StringComparison.Ordinal);
            Assert.True(asked >= 0 && said > asked && said < body.IndexOf(ai, StringComparison.Ordinal), member + " must refuse before it asks the AI");
        }
    }
}

/// <summary>A draft as Outlook gives it, with what is stored of it. Public, because the product calls it by late binding.</summary>
public sealed class StandInDraft
{
    public int BodyFormat { get; set; }

    public string? EntryID { get; set; }

    /// <summary>The HTML it was last saved with.</summary>
    public string? Stored { get; set; }

    /// <summary>What Word makes of the open document, which has none of the marks of other programs.</summary>
    public string HTMLBody { get; set; } = "<html><body><p class=\"MsoNormal\">Mine</p></body></html>";

    public string? Subject { get; set; }

    public StandInDraft Parent => this;

    public string StoreID => "S1";

    public StandInDraft Session => this;

    public object GetItemFromID(string entryId, string storeId) =>
        entryId == EntryID && storeId == StoreID ? new StandInStoredDraft { HTMLBody = Stored } : throw new InvalidOperationException("no such mail");
}

/// <summary>The same draft opened again by its id.</summary>
public sealed class StandInStoredDraft
{
    public string? HTMLBody { get; set; }
}
