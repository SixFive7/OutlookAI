using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1: what the words of a search mean (question 260). The first half holds the rule against what Outlook's own search
/// box SHOWED on the indexed test guest: thirty mails that hold the word in one place each, and the lists the box gave
/// for some seventy queries (<c>Docs/research/q260-search-truth/</c>). The rule is run here over the mails as the
/// freshness sweep reads them; the statement the index gets for the same words is <see cref="WsSqlBuilderTests"/>'
/// subject, and that both give the box's list on a real index is the live test's.
/// </summary>
public sealed class SearchWordsTests
{
    private const string Finch =
        "acrossattachment acrosssender acrosssubject attachcontent attachname body bodyaccent bodycapitals bodydigits bodydot "
        + "bodyhyphen bodylonger bodyunderscore ccaddress ccname fromaddress fromdomain fromname linkaddress phrase reversed "
        + "secondlonger subject toname twowords";

    private const string FinchAndWalnut = "acrossattachment acrosssender acrosssubject phrase reversed secondlonger twowords";

    private const string TheWordThe = "acrossattachment acrosssender acrosssubject attachcontent phrase reversed";

    private const string None = "";

    private static readonly IReadOnlyList<ComMailBrief> Mails = new[]
    {
        Mail("subject", subject: "zebrafinch report"),
        Mail("body", "a zebrafinch sat here"),
        Mail("bodylonger", "many zebrafinches sat here"),
        Mail("bodyinside", "one xzebrafinch sat here"),
        Mail("bodycapitals", "a ZEBRAFINCH sat here"),
        Mail("bodyaccent", "a zébrafinch sat here"),
        Mail("bodyhyphen", "a zebra-finch sat here"),
        Mail("bodyapart", "a zebra finch sat here"),
        Mail("bodydigits", "code zebrafinch2026 here"),
        Mail("bodyunderscore", "code zebrafinch_part here"),
        Mail("bodydot", "file zebrafinch.docx here"),
        Mail("fromname", from: "Zebrafinch Person", address: "other@example.com"),
        Mail("fromaddress", address: "zebrafinch@example.com"),
        Mail("fromdomain", address: "someone@zebrafinch.example.com"),
        Mail("toname", recipient: "Zebrafinch Person"),
        Mail("ccname", recipient: "Zebrafinch Person", recipientAddress: "copy@example.com"),
        Mail("ccaddress", recipientAddress: "zebrafinch@example.com"),
        Mail("attachname", others: new[] { "zebrafinch.txt", "other words" }),
        Mail("attachcontent", others: new[] { "notes.txt", "a zebrafinch in the attachment" }),
        Mail("linktext", "see https://example.com/abczebrafinch end"),
        Mail("linkaddress", "see this <https://example.com/zebrafinch/page> end"),
        Mail("twowords", "a zebrafinch near a walnut"),
        Mail("phrase", "the zebrafinch walnut club"),
        Mail("reversed", "the walnut zebrafinch club"),
        Mail("secondonly", "only a walnut here"),
        Mail("secondlonger", "a zebrafinch and many walnuts"),
        Mail("acrosssubject", "a walnut in the body", subject: "zebrafinch report"),
        Mail("acrosssender", "a walnut in the body", from: "Zebrafinch Person"),
        Mail("acrossattachment", "a walnut in the body", others: new[] { "notes.txt", "a zebrafinch in the attachment" }),
        Mail("nothing"),
    };

    // ------------------------------------------------------------ against the box's own lists

    [Theory]
    [InlineData("zebrafinch", Finch)]
    [InlineData("zebrafin", Finch)]
    [InlineData("ZebraFinch", Finch)]
    [InlineData("zébrafinch", Finch)]
    [InlineData("zebrafinch*", Finch)]
    [InlineData("(zebrafinch)", Finch)]
    [InlineData("zebrafinch's", Finch)]
    [InlineData("zebrafinch person", Finch)]
    [InlineData("zebrafinch@example.com", Finch)]
    [InlineData("zebrafinch@exam", Finch)]
    [InlineData("zeb", Finch + " bodyapart")]
    [InlineData("rafinch", None)]
    [InlineData("müller", None)]
    public void AWord_IsTheBeginningOfAWordAnywhereInTheMail(string query, string box)
    {
        AssertFinds(query, box);
    }

    [Theory]
    [InlineData("zebrafinch walnut")]
    [InlineData("walnut zebrafinch")]
    [InlineData("zebrafinch wal")]
    [InlineData("zebrafin wal")]
    [InlineData("zebrafinch AND walnut")]
    [InlineData("zebrafinch/walnut")]
    [InlineData("zebrafinch,walnut")]
    [InlineData("zebrafinch;walnut")]
    [InlineData("zebrafinch+walnut")]
    [InlineData("zebrafinch&walnut")]
    [InlineData("zebrafinch:walnut")]
    public void TwoWords_MayStandInDifferentFieldsAndInAnyOrder(string query)
    {
        AssertFinds(query, FinchAndWalnut);
    }

    [Theory]
    [InlineData("zebra finch", "bodyapart bodyhyphen")]
    [InlineData("zebrafinch.txt", "acrossattachment attachcontent attachname")]
    [InlineData("zebrafinch.tx", "acrossattachment attachcontent attachname")]
    [InlineData("notes.txt", "acrossattachment attachcontent")]
    [InlineData("zebrafinch.docx", "bodydot")]
    [InlineData("zebrafinch walnut.txt", "acrossattachment")]
    [InlineData("zebrafinch2026", "bodydigits")]
    [InlineData("zebrafinch_part", "bodyunderscore")]
    [InlineData("someone@zebrafinch.example.com", "fromdomain")]
    [InlineData("other@example.com", "attachname fromname")]
    [InlineData("https://example.com/zebrafinch/page", "linkaddress")]
    [InlineData("*finch", "bodyapart bodyhyphen")]
    [InlineData("zeb*finch", "bodyapart bodyhyphen")]
    [InlineData("zebrafinch#1", None)]
    public void AWordWithMarks_IsCutThere_AndEachPieceBeginsAWord(string query, string box)
    {
        AssertFinds(query, box);
    }

    [Theory]
    [InlineData("zebra-finch", "")]
    [InlineData("\"zebra-finch\"", "bodydigits bodylonger")]
    public void AHyphenatedWord_IsAlsoFoundWrittenAsOne(string query, string without)
    {
        // The box shows bodyapart and bodyhyphen only. Asked for the word as typed without a language, as here, the
        // index gives the mails that write it as one word too (guest-q5): more than the box, never less.
        AssertFinds(query, string.Join(" ", (Finch + " bodyapart").Split(' ').Except(without.Split(' '))));
    }

    [Theory]
    [InlineData("example.com")]
    [InlineData("C#")]
    [InlineData("C++")]
    public void MarksThatLeaveACommonPiece_FindEveryMail(string query)
    {
        AssertFinds(query, string.Join(" ", Mails.Select(mail => mail.EntryId)));
    }

    [Theory]
    [InlineData("the", TheWordThe)]
    [InlineData("the zebrafinch", TheWordThe)]
    [InlineData("a", "acrossattachment acrosssender acrosssubject attachcontent attachname body bodyaccent bodyapart bodycapitals bodyhyphen linktext secondlonger secondonly twowords")]
    [InlineData("zebrafinch and walnut", "secondlonger")]
    [InlineData("zebrafinch or walnut", None)]
    [InlineData("zebrafinch not walnut", "acrossattachment")]
    public void ShortAndCommonWords_AreWordsLikeAnyOther(string query, string box)
    {
        AssertFinds(query, box);
    }

    [Theory]
    [InlineData("\"zebrafinch\"", Finch, "bodydigits bodylonger")]
    [InlineData("\"zebrafinch walnut\"", "phrase", "")]
    [InlineData("\"zebrafinch person\"", "acrosssender ccname fromname toname", "")]
    [InlineData("\"zebrafinch@example.com\"", "ccaddress fromaddress fromdomain", "")]
    [InlineData("\"zebrafinch.txt\"", "attachname", "")]
    [InlineData("\"zebra finch\"", "bodyapart bodyhyphen", "")]
    [InlineData("\"zebrafin\"", None, "")]
    [InlineData("\"zebrafinch wal\"", None, "")]
    public void QuotedWords_AreAPhraseOfWholeWords(string query, string box, string without)
    {
        AssertFinds(query, string.Join(" ", box.Split(' ').Except(without.Split(' '))));
    }

    [Theory]
    [InlineData("28-12-2026")]
    [InlineData("2026-12-28")]
    [InlineData("28/12/2026")]
    [InlineData("1.234,56")]
    [InlineData("12:30")]
    public void ANumberNoMailHolds_FindsNone(string query)
    {
        AssertFinds(query, None);
    }

    [Theory]
    [InlineData("zebrafinch", "acrosssender fromaddress fromdomain fromname")]
    [InlineData("zebrafinch@example.com", "fromaddress fromdomain")]
    [InlineData("\"Zebrafinch Person\"", "acrosssender fromname")]
    public void TheSenderFilter_GivesTheListOfTheBoxsFrom(string from, string box)
    {
        SearchWords? sender = SearchWords.Parse(from, "from");
        Assert.Equal(Labels(box), Found(mail => FreshMerge.MatchesSender(mail, sender)));
    }

    [Fact]
    public void TheRecipientFilter_GivesTheListOfTheBoxsTo_AndCcBesides()
    {
        SearchWords? recipient = SearchWords.Parse("zebrafinch", "to");
        Assert.Equal(Labels("toname ccname ccaddress"), Found(mail => FreshMerge.MatchesRecipient(mail, recipient)));
    }

    [Theory]
    [InlineData("zebrafinch", "acrosssubject subject")]
    [InlineData("zebrafinch.txt", None)]
    public void TheSubjectScope_GivesTheListOfTheBoxsSubject(string query, string box)
    {
        SearchWords? words = SearchWords.Parse(query, "query");
        Assert.Equal(Labels(box), Found(mail => FreshMerge.MatchesWords(mail, words, SearchIn.SubjectOnly)));
    }

    // ------------------------------------------------------------ what the index is asked for

    [Theory]
    [InlineData("invoice", "invoice*", null)]
    [InlineData("invoice*", "invoice*", null)]
    [InlineData("O'Brien", "O*|Brien*", "O'Brien*")]
    [InlineData("report.pdf", "report*|pdf*", "report.pdf*")]
    [InlineData("alice@example.com", "alice*|example*|com*", "alice@example.com*")]
    [InlineData("(invoice)", "invoice*", null)]
    [InlineData("Q3_report", "Q3_report*", null)]
    [InlineData("inv*2026", "inv*|2026*", null)] // A star inside is a mark, and never sent.
    [InlineData("\"annual report\"", "annual report", null)]
    [InlineData("\"annual rep*\"", "annual rep*", null)]
    [InlineData("\"  annual   report \"", "annual report", null)]
    [InlineData("\"report.pdf\"", "report pdf", "report.pdf")]
    [InlineData("\"year-end rep*\"", "year end rep*", "year-end rep*")]
    public void OneWord_GivesItsPiecesOrTheWholeAsTyped(string typed, string allOf, string? inOnePiece)
    {
        SearchWord word = Assert.Single(SearchWords.Parse(typed, "query")!.Words);
        Assert.Equal(allOf.Split('|'), word.AllOf);
        Assert.Equal(inOnePiece, word.OrInOnePiece);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  \t ")]
    public void NothingTyped_IsNoCondition(string? typed)
    {
        Assert.Null(SearchWords.Parse(typed, "query"));
    }

    [Theory]
    [InlineData("invoice - april", "invoice|april")] // Marks alone say nothing.
    [InlineData("invoice \"\" april", "invoice|april")]
    [InlineData("invoice AND april", "invoice|april")]
    [InlineData("\"annual report\" 2026", "annual report|2026")]
    [InlineData("\"annual report\"2026", "annual report|2026")]
    [InlineData("invoice \"april", "invoice|april")] // A quote nobody closed.
    [InlineData("invoice\u00A0april", "invoice|april")] // A space that does not break.
    public void ATextIsReadWordByWord(string typed, string words)
    {
        Assert.Equal(words.Split('|'), SearchWords.Parse(typed, "query")!.Words.Select(word => string.Join(" ", word.Pieces)));
    }

    [Theory]
    [InlineData("1.234,56", "1.234,56")]
    [InlineData("€1.234,56", "1.234,56")]
    [InlineData("1,234.56.", "1,234.56")]
    [InlineData("28-12-2026", "28|12|2026")]
    [InlineData("12:30", "12|30")]
    [InlineData("v1.2", "v1|2")]
    public void AnAmountStaysWhole_AndADateIsCut(string typed, string pieces)
    {
        Assert.Equal(pieces.Split('|'), Assert.Single(SearchWords.Parse(typed, "query")!.Words).Pieces);
    }

    // ------------------------------------------------------------ what is refused, and what to do instead

    [Theory]
    [InlineData("invoice OR receipt", "'OR'")]
    [InlineData("invoice NOT receipt", "'NOT'")]
    [InlineData("(invoice OR receipt)", "'OR'")]
    [InlineData("invoice -receipt", "'-receipt'")]
    [InlineData("invoice -\"annual report\"", "minus")]
    public void AnOperator_IsRefused_WithWhatToDoInstead(string typed, string named)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => SearchWords.Parse(typed, "query"));
        Assert.Contains(named, refused.Message, StringComparison.Ordinal);
        Assert.Contains("one search per alternative", refused.Message, StringComparison.Ordinal);
        Assert.Contains("double quotes", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("from:alice")]
    [InlineData("invoice Subject:april")]
    [InlineData("to:\"Alice Baker\"")]
    [InlineData("attachment:report.pdf")]
    [InlineData("subject: april")]
    public void AFieldName_IsRefused_WithTheParameters(string typed)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => SearchWords.Parse(typed, "query"));
        Assert.Contains("search_in", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("invoice or receipt")]
    [InlineData("\"invoice OR receipt\"")]
    [InlineData("\"-receipt\"")]
    [InlineData("\"from:alice\"")]
    [InlineData("invoice - receipt")]
    [InlineData("year-end")]
    [InlineData("Re: from alice")]
    [InlineData("https://example.com/from:alice")]
    public void OrdinaryTextThatLooksLikeOne_IsNotRefused(string typed)
    {
        Assert.NotNull(SearchWords.Parse(typed, "query"));
    }

    [Theory]
    [InlineData("- - -")]
    [InlineData("\"...\"")]
    [InlineData("AND")]
    [InlineData("___")]
    [InlineData("\"")]
    public void ATextWithNothingToSearchFor_IsRefused(string typed)
    {
        Assert.Contains("nothing to search for", Assert.Throws<ArgumentException>(() => SearchWords.Parse(typed, "query")).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AWordTooLongForTheIndex_IsRefused_AndALongerOneThatMarksCutIsNot()
    {
        Assert.NotNull(SearchWords.Parse(new string('a', SearchWords.MaxLength - 1), "query"));
        Assert.Contains(
            "too long",
            Assert.Throws<ArgumentException>(() => SearchWords.Parse(new string('a', SearchWords.MaxLength + 1), "from")).Message,
            StringComparison.Ordinal);

        SearchWord address = Assert.Single(SearchWords.Parse("https://example.com/" + string.Join("/", Enumerable.Repeat("page", 60)), "query")!.Words);
        Assert.Null(address.OrInOnePiece);
    }

    // ------------------------------------------------------------ comparing

    [Theory]
    [InlineData("Zébra", "ZEBRA")]
    [InlineData("Ze\u0301bra", "ZEBRA")]
    [InlineData("ÅNGSTRÖM", "ANGSTROM")]
    [InlineData("日本語", "日本語")]
    [InlineData("\uD83D", "\uD83D")] // Half a character, where a long body was cut.
    [InlineData(null, "")]
    public void TextIsComparedWithoutCapitalsAndAccents(string? text, string folded)
    {
        Assert.Equal(folded, SearchWords.Fold(text));
    }

    [Theory]
    [InlineData("語", "日本語", true)] // Written without spaces: a word may start at each.
    [InlineData("invoice", "\uD83D\uDCCEinvoice", true)] // An emoji is a mark.
    [InlineData("\"annual report\"", "annual\r\n   report", true)]
    [InlineData("\"annual report\"", "annual reports", false)]
    [InlineData("\"annual rep*\"", "annual reports", true)]
    [InlineData("\"annual report\"", "biannual report", false)]
    [InlineData("\"annual report\"", "annual reports, annual report", true)]
    [InlineData("part", "zebrafinch_part", true)] // The index parts words at an underscore.
    [InlineData("zebrafinch_part", "zebrafinch_party", true)]
    [InlineData("zebrafinch_part", "zebrafinch and part", false)]
    [InlineData("email", "an e-mail", true)]
    [InlineData("28122026", "28-12-2026", false)]
    public void AFieldHoldsAWordOrAPhrase(string typed, string field, bool expected)
    {
        Assert.Equal(expected, SearchWords.Parse(typed, "query")!.MatchedBy(new[] { SearchWords.Fold(field) }));
    }

    private static void AssertFinds(string query, string box)
    {
        SearchWords? words = SearchWords.Parse(query, "query");
        Assert.Equal(Labels(box), Found(mail => FreshMerge.MatchesWords(mail, words, SearchIn.Everywhere)));
    }

    private static IEnumerable<string> Labels(string list)
    {
        return list.Split(' ', StringSplitOptions.RemoveEmptyEntries).OrderBy(label => label, StringComparer.Ordinal);
    }

    private static IEnumerable<string> Found(Func<ComMailBrief, bool> matches)
    {
        return Mails.Where(matches).Select(mail => mail.EntryId).OrderBy(label => label, StringComparer.Ordinal);
    }

    /// <summary>One of the guest's mails: its label is its id, and what is not given holds none of the words.</summary>
    private static ComMailBrief Mail(
        string label,
        string body = "nothing special here",
        string subject = "",
        string from = "Sender Person",
        string address = "sender@example.com",
        string recipient = "Test Mailbox",
        string recipientAddress = "mailbox@example.com",
        string[]? others = null)
    {
        return new ComMailBrief(
            entryId: label,
            storeDisplayName: "alice@example.com",
            storeId: null,
            folderName: "Inbox",
            folderKind: "inbox",
            subject: label + " " + subject,
            senderName: from,
            senderAddress: address,
            receivedTime: null,
            isRead: false,
            hasAttachments: others != null,
            sizeBytes: 1000,
            body: body,
            searchFields: new ComSearchFields(null, null, new[] { recipient }, new[] { recipientAddress }, others));
    }
}
