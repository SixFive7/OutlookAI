// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the words of a search mean. The first half holds the rule to what Outlook's own search box shows over an index of
/// thirty mails that hold the word in one place each: a mail the box finds may not be missed here. The rule runs over the
/// mails as the check of new mail reads them. The statement the index gets for the same words is
/// <see cref="WsSqlBuilderTests"/>' subject, and that both give the box's list on a real index is
/// <c>T2/LiveSearchWordsTests</c>'.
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
        // The box shows bodyapart and bodyhyphen only. Asked for the word as typed, the index gives the mails that write it as one
        // word too: more than the box, never less.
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
    public void ADomain_FindsEverybodyThere_InFromAndInTo()
    {
        ComMailBrief mail = Mail("one", address: "alice@mail.example", recipientAddress: "bob@desk.test");
        bool? From(string domain) => FreshMerge.MatchesSender(mail, SearchWords.Parse(domain, "from"));
        bool? To(string domain) => FreshMerge.MatchesRecipient(mail, SearchWords.Parse(domain, "to"));

        Assert.True(From("mail.example"));
        Assert.True(From("@mail.example"));
        Assert.True(To("desk.test"));
        Assert.False(From("desk.test"));
        Assert.False(To("mail.example"));
        Assert.False(From("ail.example"));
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

    /// <summary>
    /// Numbers, dates, names and letters, some beside a mail that holds only the pieces. The box's lists below are of these.
    /// </summary>
    private static readonly IReadOnlyList<ComMailBrief> MarkedMails = new[]
    {
        Mail("amount", "in total 1.234,56 now"),
        Mail("amountpieces", "first 1 then 234 then 56"),
        Mail("rate", "a rate of 3.5 points"),
        Mail("ratecomma", "a rate of 3,5 points"),
        Mail("ratepieces", "3 and 5"),
        Mail("host", "host 192.0.2.10 is up"),
        Mail("version", "build v1.2.3 is out"),
        Mail("date", "on 28-12-2026 we met"),
        Mail("datepieces", "28 people, 12 rooms, year 2026"),
        Mail("dateiso", "on 2026-12-28 we met"),
        Mail("dateslash", "on 28/12/2026 we met"),
        Mail("datepoints", "am 28.12.2026"),
        Mail("datepointspieces", "28 Leute, 12 R\u00E4ume, 2026"),
        Mail("time", "at 12:30 sharp"),
        Mail("timepieces", "12 chairs, 30 tables"),
        Mail("phone", "call +31 20 1234567"),
        Mail("phonepoints", "Tel 020.123.4567"),
        Mail("name", "then O'Brien called"),
        Mail("namejoined", "then OBrien called"),
        Mail("namecurly", "then O\u2019Brien called"),
        Mail("percent", "about 45% less"),
        Mail("euro", "it costs \u20AC50 now"),
        Mail("order", "order 4711-0815 left"),
        Mail("orderpieces", "4711 left and 0815 stayed"),
        Mail("tag", "a #hashtag here"),
        Mail("street", "Hauptstra\u00DFe 5"),
        Mail("hindi", "\u0939\u093F\u0928\u094D\u0926\u0940 \u092D\u093E\u0937\u093E"),
        Mail("underscored", "code part_number"),
        Mail("yearly", "annually reported"),
        Mail("warning", subject: "\u26A0\uFE0F Server down"),
    };

    [Theory]
    [InlineData("1.234,56", "amount")]
    [InlineData("1.234", "amount")]
    [InlineData("234", "amountpieces")]
    [InlineData("3.5", "rate")]
    [InlineData("28-12-2026", "date dateiso datepieces datepoints datepointspieces dateslash")]
    [InlineData("28.12.2026", "date dateiso datepieces datepoints datepointspieces dateslash")] // The box's list with an English or a Dutch keyboard.
    [InlineData("\"28-12-2026\"", "date datepoints dateslash")]
    [InlineData("12:30", "timepieces")]
    [InlineData("45%", "percent phonepoints")]
    [InlineData("4711-0815", "order orderpieces")]
    [InlineData("\"4711-0815\"", "order")]
    [InlineData("#hashtag", "tag")]
    [InlineData("\u26A0\uFE0F Server down", "warning")]
    [InlineData("Hauptstrasse", "street")]
    [InlineData("Hauptstra\u00DFe", "street")]
    [InlineData("\"\u0939\u093F\u0928\u094D\u0926\u0940 \u092D\u093E\u0937\u093E\"", "hindi")]
    [InlineData("number", "underscored")]
    [InlineData("\"annual rep*\"", "yearly")]
    public void NumbersNamesAndLetters_FindAtLeastWhatTheBoxShowed(string query, string box)
    {
        Assert.Empty(Labels(box).Except(FoundAmong(MarkedMails, query)));
    }

    [Theory]
    [InlineData("3,5", "ratecomma")]
    [InlineData("192.0.2.10", "host")]
    [InlineData("192.0", "host")]
    [InlineData("v1.2.3", "version")]
    [InlineData("12:30", "time")]
    [InlineData("+31 20 1234567", "phone")]
    [InlineData("020.123.4567", "phonepoints")]
    [InlineData("O'Brien", "name namejoined namecurly")]
    [InlineData("O\u2019Brien", "name namejoined namecurly")]
    [InlineData("\u20AC50", "euro")]
    [InlineData("50", "euro")]
    public void WhatAMailHoldsAsTyped_IsFound_AlsoWhereTheBoxMissesIt(string query, string mails)
    {
        Assert.Empty(Labels(mails).Except(FoundAmong(MarkedMails, query)));
    }

    [Theory]
    [InlineData("1.234,56", "amount")]
    [InlineData("3.5", "rate")]
    [InlineData("\u201Cannual report\u201D", None)]
    public void AnAmountAndAClosedPhrase_FindNoMore(string query, string mails)
    {
        Assert.Equal(Labels(mails), FoundAmong(MarkedMails, query));
    }

    /// <summary>Words with an apostrophe, straight and curly, and the same words where nothing depends on it.</summary>
    private static readonly IReadOnlyList<ComMailBrief> ApostropheMails = new[]
    {
        Mail("name", "then O'Brien called"),
        Mail("namecurly", "then O\u2019Brien called"),
        Mail("whose", "then O'Brien's dog barked"),
        Mail("whosecurly", "then O\u2019Brien\u2019s dog barked"),
        Mail("joined", "then OBrien called"),
        Mail("apart", "then Brien O called"),
        Mail("quoted", "then 'Brien' called"),
        Mail("both", "Brien called O'Brien"),
        Mail("school", "devant l'\u00E9cole demain"),
        Mail("schoolcurly", "devant l\u2019\u00E9cole demain"),
        Mail("goes", "wie geht's Ihnen"),
        Mail("goescurly", "wie geht\u2019s Ihnen"),
    };

    /// <summary>
    /// In a German, French or Italian mail the index ends a word at an apostrophe and begins another after it, and in an English or
    /// a Dutch one, or one that names no language, it is one word. Outlook does not say which a new mail is, so what is found in one
    /// of the two only is left to the index, and the rest is certain.
    /// </summary>
    [Theory]
    [InlineData("Brien", "apart both quoted", "name namecurly whose whosecurly")]
    [InlineData("\"Brien\"", "apart both quoted", "name namecurly whose whosecurly")]
    [InlineData("O Brien", "apart both", "name namecurly whose whosecurly")]
    [InlineData("\"O Brien\"", None, "both name namecurly whose whosecurly")]
    [InlineData("\"O Brien called\"", None, "name namecurly")]
    [InlineData("OBrien", "joined", "both name whose")] // The other way round, and no language files the curly one so.
    [InlineData("O'Br", "apart both joined name namecurly whose whosecurly", None)]
    [InlineData("O'Brien", "apart both joined name namecurly whose whosecurly", None)]
    [InlineData("O\u2019Brien", "apart both joined name namecurly whose whosecurly", None)]
    [InlineData("\"O'Brien\"", "both joined name namecurly", "whose whosecurly")]
    [InlineData("\"O\u2019Brien\"", "both joined name namecurly", "whose whosecurly")]
    [InlineData("\"O'Brien*\"", "both joined name namecurly whose whosecurly", None)]
    [InlineData("\"O'Brien's\"", "whose whosecurly", None)]
    [InlineData("\"then O'Brien called\"", "joined name namecurly", None)]
    [InlineData("\u00E9cole", None, "school schoolcurly")]
    [InlineData("ecol", None, "school schoolcurly")]
    [InlineData("\"\u00E9cole demain\"", None, "school schoolcurly")]
    [InlineData("l'\u00E9cole", "school schoolcurly", None)]
    [InlineData("\"devant l'\u00E9cole\"", "school schoolcurly", None)]
    [InlineData("geht", "goes goescurly", None)]
    [InlineData("\"geht\"", None, "goes goescurly")]
    [InlineData("\"wie geh*\"", "goes goescurly", None)]
    [InlineData("\"geht Ihnen\"", None, None)]
    [InlineData("\"geht Ihnen*\"", None, "goes goescurly")] // The star opens the word, and what follows it is Ihnen only where it goes on to the s.
    [InlineData("\"s\"", None, "goes goescurly whose whosecurly")]
    [InlineData("Brien barked", None, "whose whosecurly")]
    [InlineData("Brien missing", None, None)]
    public void WhetherAnApostropheEndsAWord_GoesByTheLanguageOfTheMail_SoOnlyTheIndexCanSay(string query, string found, string onlyTheIndexCanSay)
    {
        Assert.Equal((found, onlyTheIndexCanSay), (string.Join(" ", Among(ApostropheMails, query, true)), string.Join(" ", Among(ApostropheMails, query, null))));
    }

    [Theory]
    [InlineData("Pat O'Brien", "pat@example.com", "Brien", null)]
    [InlineData("Pat O\u2019Brien", "pat@example.com", "Brien", null)]
    [InlineData("Pat O'Brien", "pat@example.com", "\"O Brien\"", null)]
    [InlineData("Pat O'Brien", "pat@example.com", "\"Pat O'Brien\"", true)]
    [InlineData("Pat O\u2019Brien", "pat@example.com", "\"Pat O'Brien\"", true)]
    [InlineData("Pat O'Brien", "pat@example.com", "O\u2019Brien", true)]
    [InlineData("Pat O'Brien", "pat@example.com", "pat brien", null)]
    [InlineData("Pat O'Brien", "pat@example.com", "pat connor", false)]
    [InlineData("Brien Pat", "pat@example.com", "Brien", true)]
    [InlineData("Pat", "pat.o'brien@example.com", "brien@example.com", null)]
    [InlineData("Pat", "pat.o'brien@example.com", "o'brien@example.com", true)]
    [InlineData("Pat", "pat.o'brien@example.com", "example.com", true)]
    public void AnApostropheInANameOrAnAddress_IsReadTheSameWayInFromAndTo(string name, string address, string asked, bool? expected)
    {
        ComMailBrief from = Mail("from", from: name, address: address);
        ComMailBrief to = Mail("to", recipient: name, recipientAddress: address);
        Assert.Equal(
            (expected, expected, (bool?)false, (bool?)false),
            (FreshMerge.MatchesSender(from, SearchWords.Parse(asked, "from")), FreshMerge.MatchesRecipient(to, SearchWords.Parse(asked, "to")),
                FreshMerge.MatchesSender(Mail("other", address: "sender@mail.test"), SearchWords.Parse(asked, "from")),
                FreshMerge.MatchesRecipient(Mail("other", recipientAddress: "mailbox@mail.test"), SearchWords.Parse(asked, "to"))));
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
    [InlineData("\u201Cannual report\u201D", "annual report", null)]
    [InlineData("\u201Eannual report\u201C", "annual report", null)]
    [InlineData("28.12.2026", "28*|12*|2026*", "28.12.2026*")]
    [InlineData("1.234,56", "1.234,56*", null)]
    [InlineData("\u20AC3,50", "3,50*", null)]
    [InlineData("\u05D3\u05D5\"\u05D7", "\u05D3\u05D5*|\u05D7*", "\u05D3\u05D5\u05F4\u05D7*")] // The whole with Hebrew's own mark, because a quote ends the index's phrase.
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
    [InlineData("(invoice)AND(april)", "invoice|april")]
    [InlineData("BRAND(new)", "BRAND new")]
    [InlineData("invoice | april", "invoice|april")] // Outlook's box reads no OR in it.
    [InlineData("invoice|april", "invoice april")]
    [InlineData("\"annual report\" 2026", "annual report|2026")]
    [InlineData("\"annual report\"2026", "annual report|2026")]
    [InlineData("invoice \"april", "invoice|april")] // A quote nobody closed.
    [InlineData("invoice\u00A0april", "invoice|april")] // A space that does not break.
    [InlineData("\u26A0\uFE0F Server down", "Server|down")] // An emoji, whose second character is a mark on the first.
    [InlineData("invoice \u2764\uFE0F", "invoice")]
    [InlineData("\u26A0\uFE0Finvoice", "invoice")]
    [InlineData("1\uFE0F\u20E3 step", "1|step")] // The 1 in a box.
    [InlineData("invoice \u0301", "invoice")] // An accent on nothing.
    [InlineData("invoice _\u0301", "invoice")]
    [InlineData("re\u0301sume\u0301", "re\u0301sume\u0301")] // An accent on its letter is part of the word.
    [InlineData("\u0939\u093F\u0928\u094D\u0926\u0940", "\u0939\u093F\u0928\u094D\u0926\u0940")] // So is a vowel sign of Hindi.
    [InlineData("\uD842\uDFB7\u91CE", "\uD842\uDFB7\u91CE")] // A letter of two characters.
    [InlineData("\u05D3\u05D5\"\u05D7 \u05DE\u05E2\"\u05DE", "\u05D3\u05D5 \u05D7|\u05DE\u05E2 \u05DE")] // Hebrew abbreviations: their quote opens no phrase.
    [InlineData("\u05D3\u05D5\u201D\u05D7 april", "\u05D3\u05D5 \u05D7|april")]
    [InlineData("\"\u05D3\u05D5\"\u05D7 \u05E9\u05E0\u05EA\u05D9\" april", "\u05D3\u05D5 \u05D7 \u05E9\u05E0\u05EA\u05D9|april")] // And closes none.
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
    [InlineData("3.5", "3.5")]
    [InlineData("0,75", "0,75")]
    [InlineData("1.234", "1.234")]
    [InlineData("1234.56", "1234.56")]
    [InlineData("1,234,567.89", "1,234,567.89")]
    [InlineData("1.234.567.890", "1.234.567.890")]
    [InlineData("28.12.2026", "28|12|2026")]
    [InlineData("192.0.2.10", "192|0|2|10")]
    [InlineData("192.168.100.200", "192|168|100|200")]
    [InlineData("1.2.3", "1|2|3")]
    [InlineData("1.2.x", "1|2|x")]
    [InlineData("020.123.4567", "020|123|4567")]
    [InlineData("020.1234567", "020|1234567")]
    [InlineData("0.123.456", "0|123|456")]
    [InlineData("10,20,30", "10|20|30")]
    [InlineData("1,23,456", "1|23|456")]
    [InlineData("1.234,567.890", "1|234|567|890")]
    public void AnAmountStaysWhole_AndEveryOtherNumberIsCut(string typed, string pieces)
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
    [InlineData("Rechnung ODER Quittung", "'ODER'")]
    [InlineData("Rechnung NICHT Quittung", "'NICHT'")]
    [InlineData("facture OU devis", "'OU'")]
    [InlineData("facture SAUF devis", "'SAUF'")]
    [InlineData("fatura NÃO recibo", "'NÃO'")]
    [InlineData("factuur OF offerte", "'OF'")]
    [InlineData("factuur NIET(offerte)", "'NIET'")]
    [InlineData("invoice NOT(receipt)", "'NOT'")]
    [InlineData("(invoice)OR(receipt)", "'OR'")]
    [InlineData("OR(receipt)", "'OR'")]
    [InlineData("invoice -(receipt)", "'-(receipt)'")]
    [InlineData("invoice -#receipt", "'-#receipt'")]
    [InlineData("invoice (-2026)", "'(-2026)'")]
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
    [InlineData("onderwerp:\"onze offerte\"")]
    public void AFieldName_IsRefused_WithTheParameters(string typed)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => SearchWords.Parse(typed, "query"));
        Assert.Contains("search_in", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("from:alice", "the parameter from")]
    [InlineData("van:alice", "the parameter from")]
    [InlineData("Von:alice", "the parameter from")]
    [InlineData("aan:alice", "the parameter to")]
    [InlineData("date:today", "after and before")]
    [InlineData("older_than:7d", "after and before")]
    [InlineData("read:no", "unread_only")]
    [InlineData("isread:no", "unread_only")]
    [InlineData("hasattachments:yes", "has_attachments")]
    [InlineData("attachment:report.pdf", "file's name as a word")]
    [InlineData("filename:report.pdf", "file's name as a word")]
    [InlineData("category:travel", "category's name as a word")]
    [InlineData("kind:email", "leave it out")]
    [InlineData("importance:high", "leave it out")]
    [InlineData("size:>1MB", "leave it out")]
    [InlineData("messagesize:large", "leave it out")]
    [InlineData("hasflag:true", "leave it out")]
    [InlineData("followupflag:follow", "leave it out")]
    [InlineData("due:today", "leave it out")]
    [InlineData("flag:red", "leave it out")]
    [InlineData("sender:alice", "the parameter from")]
    [InlineData("recipient:alice", "the parameter to")]
    [InlineData("participants:alice", "the parameter from or to")]
    [InlineData("contents:plan", "search_in")]
    [InlineData("onderwerp:offerte", "search_in")]
    [InlineData("bijlage:plan.pdf", "file's name as a word")]
    [InlineData("categorie:reizen", "category's name as a word")]
    [InlineData("objet:facture", "search_in")]
    [InlineData("asunto:factura", "search_in")]
    [InlineData("Betreff:Rechnung", "search_in")]
    [InlineData("de:alice", "the parameter from")]
    [InlineData("para:alice", "the parameter to")]
    [InlineData("anexo:plano.pdf", "file's name as a word")]
    public void AFieldName_IsRefused_WithWhatToDoInstead(string typed, string instead)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => SearchWords.Parse("invoice " + typed, "query"));
        Assert.Contains("'" + typed + "' names a field", refused.Message, StringComparison.Ordinal);
        Assert.Contains(instead, refused.Message, StringComparison.Ordinal);
        Assert.Contains("double quotes", refused.Message, StringComparison.Ordinal);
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
    [InlineData("Betreff: Rechnung")]
    [InlineData("Fwd: AW: invoice")]
    [InlineData("12:30")]
    [InlineData("mailto:alice@example.com")]
    [InlineData("oder nicht")]
    [InlineData("NOTICE OF TERMINATION")] // A subject in capitals: there OF is a word of it.
    [InlineData("facture ou devis")]
    [InlineData("invoice NO 12")]
    [InlineData("Objet: facture")]
    [InlineData("Onderwerp: offerte")] // The heading of a mail, copied: only what follows at once is a field's.
    [InlineData("Sender: Alice Baker")]
    [InlineData("contents: one plan")]
    [InlineData("invoice - (receipt)")]
    [InlineData("ORDER(2)")]
    [InlineData("\u201Cfrom:alice\u201D")]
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
    [InlineData("\u2764\uFE0F")]
    [InlineData("\u0301")]
    [InlineData("_\u0301")]
    [InlineData("\"\u2764\uFE0F\"")]
    public void ATextWithNothingToSearchFor_IsRefused(string typed)
    {
        Assert.Contains("nothing to search for", Assert.Throws<ArgumentException>(() => SearchWords.Parse(typed, "query")).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AWordOfAnyLength_IsAskedFor()
    {
        string word = new('a', 500), address = "https://example.com/" + string.Join("/", Enumerable.Repeat("page", 60));
        Assert.Equal(word + "*", Assert.Single(Assert.Single(SearchWords.Parse(word, "query")!.Words).AllOf));
        Assert.Equal(address + "*", Assert.Single(SearchWords.Parse(address, "query")!.Words).OrInOnePiece);
    }

    // ------------------------------------------------------------ comparing

    [Theory]
    [InlineData("Zébra", "ZEBRA")]
    [InlineData("Ze\u0301bra", "ZEBRA")]
    [InlineData("ÅNGSTRÖM", "ANGSTROM")]
    [InlineData("日本語", "日本語")]
    [InlineData("Stra\u00DFe", "STRASSE")]
    [InlineData("Sm\u00F8rrebr\u00F8d", "SMORREBROD")]
    [InlineData("\u0141\u00F3d\u017A", "LODZ")]
    [InlineData("\u00C6r\u00F8", "AERO")]
    [InlineData("\u0153uvre", "OEUVRE")]
    [InlineData("\uFB01nal", "FINAL")] // One sign for f and i.
    [InlineData("\uFF21\uFF11", "A1")] // Full-width.
    [InlineData("\uD55C\uAE00", "\uD55C\uAE00")] // A Korean syllable stays one.
    [InlineData("\u2122 \u00BD", "\u2122 \u00BD")] // A sign is not a letter.
    [InlineData("\u26A0\uFE0F", "\u26A0")]
    [InlineData("\uD801\uDC28\uD801", "\uD801\uDC00\uD801")] // A small letter of two characters, and half of the next.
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
    [InlineData("zebrafinch", "a zebra\u00ADfinch", true)] // A hyphen that shows at the end of a line only.
    [InlineData("\"annual rep*\"", "annually reported", true)] // The star opens every word, as in the box.
    [InlineData("\"annual report\"", "annually report", false)]
    [InlineData("\"annual rep*\"", "biannually reported", false)]
    [InlineData("\"annual rep*\"", "annually we reported", false)]
    [InlineData("strasse", "Hauptstra\u00DFe", false)] // Not the beginning of a word.
    [InlineData("resume", "my r\u00E9sum\u00E9", true)]
    [InlineData("re\u0301sume\u0301", "my r\u00E9sum\u00E9", true)]
    [InlineData("\u0928", "\u0939\u093F\u0928\u094D\u0926\u0940", false)] // Inside a word of Hindi, behind a vowel sign.
    [InlineData("\u91CE", "\uD842\uDFB7\u91CE\u5BB6", true)]
    [InlineData("\uD801\uDC00", "\uD801\uDC28", true)] // A capital of two characters finds its small letter,
    [InlineData("\uD801\uDC28", "\uD801\uDC00", true)] // and the other way round.
    [InlineData("brien", "'Brien' he said", true)] // A quote, with no letter before it.
    [InlineData("26", "of '26", true)]
    [InlineData("\"mr o'brien year end\"", "Mr O'Brien, year-end", true)] // Its apostrophe goes, the hyphen stays.
    [InlineData("\"mr o'brien year-end\"", "Mr O\u2019Brien yearend", true)]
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

    private static IEnumerable<string> Found(Func<ComMailBrief, bool?> matches)
    {
        return Mails.Where(mail => matches(mail) == true).Select(mail => mail.EntryId).OrderBy(label => label, StringComparer.Ordinal);
    }

    private static IEnumerable<string> FoundAmong(IReadOnlyList<ComMailBrief> mails, string query) => Among(mails, query, true);

    /// <summary>The mails of which the check of new mail says this: found, not found, or null, that only the index can say.</summary>
    private static IEnumerable<string> Among(IReadOnlyList<ComMailBrief> mails, string query, bool? said)
    {
        SearchWords? words = SearchWords.Parse(query, "query");
        return mails.Where(mail => FreshMerge.MatchesWords(mail, words, SearchIn.Everywhere) == said).Select(mail => mail.EntryId)
            .OrderBy(label => label, StringComparer.Ordinal);
    }

    /// <summary>A mail whose label is its id. What is not given holds none of the words.</summary>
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
            searchFields: new ComSearchFields(
                null, null, new[] { recipient }, new[] { recipientAddress }, others,
                senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true, othersComplete: true));
    }
}
