// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The statements that ask the Windows Search index, and what none of them may hold. <see cref="WsSqlBuilder"/> gives
/// the reason for each rule.
/// </summary>
public sealed class WsSqlBuilderTests
{
    private const string SyntheticScope = "mapi16://{S-1-5-21-1111111111-2222222222-3333333333-1001}/alice@example.com($deadbeef)";

    private static IndexQuery BaseQuery() => new()
    {
        Scope = SyntheticScope,
        Words = Words("factuur"),
        WordLanguage = Language,
    };

    /// <summary>No PC here has this language, so a statement that holds it has it from the query.</summary>
    private const int Language = 1031;

    private static SearchWords Words(string typed) => SearchWords.Parse(typed, "query")!;

    /// <summary>What stands before the conditions when words are looked for everywhere.</summary>
    private static readonly string Group = "WITH (" + string.Join(", ", WsSqlBuilder.SearchedColumns) + ") AS #G0 ";

    /// <summary>Everything after WHERE, because System.Kind may stand in the SELECT.</summary>
    private static string WhereClause(string sql)
    {
        const string marker = " FROM SystemIndex WHERE ";
        int cut = sql.IndexOf(marker, StringComparison.Ordinal);
        return cut < 0 ? sql : sql.Substring(cut + marker.Length);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_DefaultShape_MatchesProvenProbeQuery()
    {
        string sql = WsSqlBuilder.Build(BaseQuery());

        Assert.StartsWith("SELECT TOP 25 ", sql, StringComparison.Ordinal);
        Assert.StartsWith(Group + $"SCOPE='{SyntheticScope}' AND " + Word("factuur") + " ORDER BY", WhereClause(sql), StringComparison.Ordinal);

        // With a scope there is no condition on the kind: an attachment has the kind of its file, and asking for
        // 'document' missed 22.6% of them. IndexRowFilter decides on the rows that come back.
        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
        Assert.EndsWith(" ORDER BY System.Message.DateReceived DESC", sql, StringComparison.Ordinal);
    }

    // --------------------------------------------- search_in

    [Fact]
    public void Build_DefaultSearchIn_IsEverywhere()
    {
        Assert.Equal(SearchIn.Everywhere, new IndexQuery().SearchIn);
        Assert.Equal(SearchIn.Everywhere, SearchInValues.Default);
    }

    /// <summary>
    /// The seventeen properties Outlook's own search box looks in, read out of the statement it sends. Without one of
    /// them the box shows mail that this search misses, and no other test would notice.
    /// </summary>
    [Fact]
    public void TheSearchedColumns_AreTheOnesOutlooksBoxLooksIn()
    {
        Assert.Equal(
            "System.Subject, System.Message.FromName, System.Message.FromAddress, System.Message.SenderName, System.Message.SenderAddress, "
            + "System.Message.BccName, System.Message.CcName, System.Message.ToName, System.Message.AttachmentContents, "
            + "System.Message.ToAddress, System.Message.CcAddress, System.Message.BccAddress, System.Search.Contents, "
            + "System.Message.AttachmentNames, System.Keywords, System.Calendar.Location, System.Message.ToDoTitle",
            string.Join(", ", WsSqlBuilder.SearchedColumns));
        Assert.Subset(WsSqlBuilder.SearchedColumns.ToHashSet(), WsSqlBuilder.SenderColumns.ToHashSet());
        Assert.Subset(WsSqlBuilder.SearchedColumns.ToHashSet(), WsSqlBuilder.RecipientColumns.ToHashSet());
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_NeverEmitsUnqualifiedContains_Sf6RecallBug()
    {
        // A CONTAINS without a column looks in System.Search.Contents alone, which has no subject: about 3.4% of the
        // mails are not found by a word that stands in their subject. So every condition names where it looks.
        foreach (SearchIn scope in new[] { SearchIn.Everywhere, SearchIn.SubjectOnly, SearchIn.BodyOnly })
        {
            var query = BaseQuery();
            query.SearchIn = scope;
            query.Words = Words("factuur betaling");

            string sql = WsSqlBuilder.Build(query);

            Assert.DoesNotContain("CONTAINS('", sql, StringComparison.Ordinal);
            Assert.Contains(scope == SearchIn.Everywhere ? "CONTAINS(#G0" : "CONTAINS(System.", sql, StringComparison.Ordinal);
        }
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(SearchIn.SubjectOnly, "CONTAINS(System.Subject, '{0}')", "System.Search.Contents")]
    [InlineData(
        SearchIn.BodyOnly,
        "(CONTAINS(System.Search.Contents, '{0}') OR CONTAINS(System.Message.AttachmentContents, '{0}'))",
        "CONTAINS(System.Subject")]
    public void Build_NarrowedSearchIn_LooksInTheSubjectOrInTheTextAndThatOfTheAttachments(SearchIn searchIn, string condition, string other)
    {
        // A mail's own row has the text of its attachments in a property of its own. Without that one, a word of an
        // attachment is not found where attachment hits are switched off.
        var query = BaseQuery();
        query.SearchIn = searchIn;
        query.Words = Words("balans energie");

        string sql = WsSqlBuilder.Build(query);

        Assert.EndsWith(
            " AND " + In(Language, condition.Replace("{0}", "\"balans*\"", StringComparison.Ordinal)) + " AND "
            + In(Language, condition.Replace("{0}", "\"energie*\"", StringComparison.Ordinal)) + " ORDER BY System.Message.DateReceived DESC",
            sql,
            StringComparison.Ordinal);
        Assert.DoesNotContain("WITH (", sql, StringComparison.Ordinal);
        Assert.DoesNotContain(other, sql, StringComparison.Ordinal);
    }

    /// <summary>
    /// One CONTAINS for each word: two words in one CONTAINS would miss the mail that has one in the subject and the
    /// other in the text.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EveryWordIsAskedByItself_SoTheWordsMayStandApart()
    {
        var query = BaseQuery();
        query.Words = Words("factuur betaling \"laatste herinnering\"");

        Assert.Contains(
            " AND " + Word("factuur") + " AND " + Word("betaling") + " AND CONTAINS(#G0, '\"laatste herinnering\"', 1031) ORDER BY",
            WsSqlBuilder.Build(query),
            StringComparison.Ordinal);
    }

    /// <summary>
    /// A word with a mark in it: its pieces or the word as typed, in brackets, so that the OR does not widen the
    /// statement. A word with an apostrophe is asked with the straight one and with the curly one, because to the index
    /// these are two words.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("o'brien.txt walnut")]
    [InlineData("o\u2019brien.txt walnut")]
    public void Build_AWordWithAMark_AsksItsPiecesOrItself(string typed)
    {
        var query = BaseQuery();
        query.Words = Words(typed);

        Assert.Contains(
            " AND " + InFour(
                "((" + Asked("o*") + " AND " + Asked("brien*") + " AND " + Asked("txt*") + ") OR ("
                + Asked("o''brien.txt*") + " OR " + Asked("o\u2019brien.txt*") + "))")
            + " AND " + Word("walnut") + " ORDER BY",
            WsSqlBuilder.Build(query),
            StringComparison.Ordinal);
    }

    /// <summary>
    /// The group stands before every condition, also before the kinds of a search without a scope: Windows Search takes
    /// it nowhere else.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_TheGroupStandsFirst_AndOnlyWhereItIsUsed()
    {
        var query = BaseQuery();
        query.Scope = null;
        Assert.StartsWith(Group + "(System.Kind=", WhereClause(WsSqlBuilder.Build(query)), StringComparison.Ordinal);

        query.Words = null;
        query.Sender = Words("alice");
        Assert.DoesNotContain("WITH (", WsSqlBuilder.Build(query), StringComparison.Ordinal);
    }

    /// <summary>
    /// Where Windows cuts a word with a digit, an underscore or a mark depends on the language, and it cuts each mail
    /// in the mail's own. So such a word is asked in the language of the query, without one, in English and with 0. A
    /// word of letters is asked once.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("\"annual report\"", "CONTAINS(#G0, '\"annual report\"')", 1)]
    [InlineData("invoices", "CONTAINS(#G0, '\"invoices*\"')", 1)]
    [InlineData("3.5", "CONTAINS(#G0, '\"3.5*\"')", 4)]
    [InlineData("2026", "CONTAINS(#G0, '\"2026*\"')", 4)]
    [InlineData("part_number", "CONTAINS(#G0, '\"part_number*\"')", 4)]
    [InlineData("\"zebra-finch\"", "(CONTAINS(#G0, '\"zebra finch\"') OR CONTAINS(#G0, '\"zebra-finch\"'))", 4)]
    public void Build_AsksInAsManyLanguagesAsAWordDependsOn(string typed, string condition, int languages)
    {
        var query = BaseQuery();
        query.Words = Words(typed);
        string asked = languages == 1 ? In(Language, condition) : InFour(condition);
        Assert.Contains("' AND " + asked + " ORDER BY", WsSqlBuilder.Build(query), StringComparison.Ordinal);

        // English is asked once where the query has it already.
        query.WordLanguage = 1033;
        asked = languages == 1 ? In(1033, condition) : "(" + In(1033, condition) + " OR " + condition + " OR " + In(0, condition) + ")";
        Assert.Contains("' AND " + asked + " ORDER BY", WsSqlBuilder.Build(query), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_PeopleAreAskedInTheSameLanguages()
    {
        var query = BaseQuery();
        query.Words = null;
        query.Sender = Words("alice");
        query.Recipient = Words("bob7");

        string sql = WsSqlBuilder.Build(query);

        Assert.Equal(4, CountOccurrences(sql, "'\"alice*\"', 1031)"));
        Assert.Equal(6, CountOccurrences(sql, "'\"bob7*\"', 1031)"));
        Assert.Equal(6, CountOccurrences(sql, "'\"bob7*\"')"));
        Assert.Equal(6, CountOccurrences(sql, "'\"bob7*\"', 1033)"));
        Assert.Equal(6, CountOccurrences(sql, "'\"bob7*\"', 0)"));
        Assert.Equal(28, CountOccurrences(sql, "CONTAINS("));
    }

    /// <summary>
    /// Without a number Windows takes the user's regional format, and 0 is another language again, so the query has to
    /// name one.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(null)]
    [InlineData(0)]
    public void Build_WordsWithoutALanguage_AreRefused_AndAQueryWithoutWordsNeedsNone(int? language)
    {
        foreach (Action<IndexQuery> ask in new Action<IndexQuery>[] { q => q.Words = Words("alice"), q => q.Sender = Words("alice"), q => q.Recipient = Words("alice") })
        {
            IndexQuery query = new() { Scope = SyntheticScope, WordLanguage = language };
            Assert.DoesNotContain("CONTAINS", WsSqlBuilder.Build(query), StringComparison.Ordinal);
            ask(query);
            Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
        }
    }

    /// <summary>A condition without a language.</summary>
    private static string Asked(string what) => "CONTAINS(#G0, '\"" + what + "\"')";

    /// <summary>A word of letters outside quotes: by its beginning, and in the language of the query alone.</summary>
    private static string Word(string word) => In(Language, Asked(word + "*"));

    private static string In(int language, string condition) => condition.Replace("')", "', " + language + ")", StringComparison.Ordinal);

    /// <summary>The four conditions for a word that depends on the language.</summary>
    private static string InFour(string condition)
        => "(" + In(Language, condition) + " OR " + condition + " OR " + In(1033, condition) + " OR " + In(0, condition) + ")";

    // --------------------------------------------- how much one statement may ask

    /// <summary>
    /// Windows answers "Catastrophic failure" to a statement whose conditions lie a hundred deep. These four do,
    /// measured on a PC, and are refused before they are sent, with what the user can do.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(99, false, false, 0)]
    [InlineData(95, true, false, 0)]
    [InlineData(97, false, true, 0)]
    [InlineData(60, false, false, 40)]
    public void Build_WhatWindowsFailedOn_IsRefusedWithWhatToDo(int words, bool filters, bool marked, int folders)
    {
        ArgumentException refused = Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(Long(words, filters, marked, folders)));
        Assert.Contains("fewer words", refused.Message, StringComparison.Ordinal);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(80, false, false, 0)]
    [InlineData(80, true, false, 0)]
    [InlineData(40, true, true, 0)] // Twelve conditions each, for the four languages.
    [InlineData(30, false, false, 40)]
    [InlineData(20, true, false, 60)]
    public void Build_AsManyWordsAsAnybodyTypes_AreAsked(int words, bool filters, bool marked, int folders)
    {
        Assert.Contains("word" + (words - 1) + "x", WsSqlBuilder.Build(Long(words, filters, marked, folders)), StringComparison.Ordinal);
    }

    /// <summary>A search that ran can be asked again with one condition more, and must not fail then.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AStatementThatRuns_AlsoRunsWithTheOrderKey()
    {
        int most = Enumerable.Range(1, 200).TakeWhile(words => Runs(Long(words, false, false, 0), false)).Last();
        Assert.InRange(most, 80, 98);
        Assert.True(Runs(Long(most, false, false, 0), true));
        Assert.False(Runs(Long(most + 1, false, false, 0), false));

        // A link, which its marks cut into as many words, is refused as well.
        var link = BaseQuery();
        link.Words = Words(string.Join("/", Enumerable.Repeat("page", 98)));
        Assert.False(Runs(link, false));
    }

    /// <summary>
    /// What counts is how deep the conditions lie, not how many stand side by side: a name is looked for in six
    /// properties.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_ManyNamesInEveryProperty_AreAsked()
    {
        var query = BaseQuery();
        query.Recipient = Words(string.Join(" ", Enumerable.Range(0, 70).Select(i => "name" + (char)('a' + (i % 26)) + (char)('a' + (i / 26)))));
        Assert.True(Runs(query, false));
    }

    private static bool Runs(IndexQuery query, bool withTheOrderKey)
    {
        try
        {
            WsSqlBuilder.Build(query, null, withTheOrderKey);
            return true;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    private static IndexQuery Long(int words, bool filters, bool marked, int folders)
    {
        IndexQuery query = BaseQuery();
        string Letters(int i) => string.Concat(i.ToString(System.Globalization.CultureInfo.InvariantCulture).Select(digit => (char)('a' + (digit - '0'))));
        query.Words = Words(string.Join(" ", Enumerable.Range(0, words).Select(i => marked ? Letters(i) + "x.word" + i + "x" : i == words - 1 ? "word" + i + "x" : "word" + Letters(i) + "x")));
        query.FolderPathsAnyOf = folders == 0 ? null : Enumerable.Range(0, folders).Select(i => "/alice@example.com/f" + i).ToArray();
        if (filters)
        {
            query.ReceivedOnOrAfterUtc = new DateTime(2026, 7, 1, 0, 0, 0, DateTimeKind.Utc);
            query.ReceivedBeforeUtc = new DateTime(2026, 7, 20, 0, 0, 0, DateTimeKind.Utc);
            query.IsRead = false;
            query.HasAttachments = true;
        }

        return query;
    }

    private static int CountOccurrences(string haystack, string needle)
    {
        int count = 0;
        int index = haystack.IndexOf(needle, StringComparison.Ordinal);
        while (index >= 0)
        {
            count++;
            index = haystack.IndexOf(needle, index + needle.Length, StringComparison.Ordinal);
        }

        return count;
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_RejectsUnknownSearchIn()
    {
        var query = BaseQuery();
        query.SearchIn = (SearchIn)99;

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    [Theory]
    [InlineData(null, SearchIn.Everywhere)]
    [InlineData("", SearchIn.Everywhere)]
    [InlineData("   ", SearchIn.Everywhere)]
    [InlineData("everywhere", SearchIn.Everywhere)]
    [InlineData("subject_and_body", SearchIn.Everywhere)] // An older name of the default, which is still taken.
    [InlineData(" Subject_And_Body ", SearchIn.Everywhere)]
    [InlineData("subject", SearchIn.SubjectOnly)]
    [InlineData("SUBJECT", SearchIn.SubjectOnly)]
    [InlineData("subject_only", SearchIn.SubjectOnly)]
    [InlineData("body", SearchIn.BodyOnly)]
    [InlineData("Body", SearchIn.BodyOnly)]
    [InlineData("body_only", SearchIn.BodyOnly)]
    public void SearchInValues_Parse_AcceptsWireNamesAndDefaultsWhenOmitted(string? value, SearchIn expected)
    {
        Assert.Equal(expected, SearchInValues.Parse(value));
    }

    [Theory]
    [InlineData("all")]
    [InlineData("sender")]
    [InlineData("all_properties")]
    [InlineData("subject and body")]
    public void SearchInValues_Parse_RejectsUnknownValuesWithTheValidOnesNamed(string value)
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() => SearchInValues.Parse(value));

        foreach (string wireName in SearchInValues.WireNames)
        {
            Assert.Contains(wireName, ex.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void SearchInValues_EveryWireNameIsItsOwnPlaceToLook()
    {
        Assert.Equal(new[] { "everywhere", "subject", "body" }, SearchInValues.WireNames);
        Assert.Equal(
            new[] { SearchIn.Everywhere, SearchIn.SubjectOnly, SearchIn.BodyOnly }, SearchInValues.WireNames.Select(SearchInValues.Parse));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_MailKindOnly_IsTheOnlyShapeThatStillNarrowsByKind()
    {
        // For the product's own questions, where the row has to be a mail (KindFilter.MailKindOnly). A search by kind
        // would leave out meeting requests.
        var query = BaseQuery();
        query.Kinds = KindFilter.MailKindOnly;

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.Kind='email'", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("System.Kind='document'", sql, StringComparison.Ordinal);
    }

    /// <summary>
    /// What a search without attachment hits sends, and <c>thread</c>. With a scope only Outlook's rows come back, and
    /// <see cref="IndexRowFilter"/> decides which of them count. A condition on the kind would leave out the meeting
    /// requests.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_MessagesOnly_EmitsNoKindPredicateUnderAScope()
    {
        var query = BaseQuery();
        query.Kinds = KindFilter.MessagesOnly;

        string sql = WsSqlBuilder.Build(query);

        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_MessagesOnly_Unscoped_StillEnumeratesKinds()
    {
        string sql = WsSqlBuilder.Build(new IndexQuery
        {
            Kinds = KindFilter.MessagesOnly,
            ConversationIdEquals = "ABCDEF0123456789",
        });

        Assert.Contains("System.Kind='email'", sql, StringComparison.Ordinal);
        Assert.Contains("System.Kind='calendar'", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_Unscoped_EnumeratesTheAttachmentKinds_SoTheFileSystemStaysOut()
    {
        // Without a scope the index also gives files on the disk, and a list of kinds keeps most of them out. It has
        // every kind that was seen on a mail or an attachment.
        var query = BaseQuery();
        query.Scope = null;

        string sql = WsSqlBuilder.Build(query);

        foreach (string kind in IndexRowFilter.UnscopedKinds)
        {
            Assert.Contains($"System.Kind='{kind}'", sql, StringComparison.Ordinal);
        }

        Assert.Contains("System.Kind='picture'", sql, StringComparison.Ordinal);
        Assert.Contains("System.Kind='communication'", sql, StringComparison.Ordinal);
        Assert.Contains("System.Kind='calendar'", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_TopOverride_EmitsTheOverFetchedTop_NotTheRequestedOne()
    {
        var query = BaseQuery();
        query.Top = 26;

        Assert.StartsWith("SELECT TOP 62 ", WsSqlBuilder.Build(query, 62), StringComparison.Ordinal);
        Assert.StartsWith("SELECT TOP 26 ", WsSqlBuilder.Build(query, null), StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query, 0));
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query, WsSqlBuilder.MaxTop + 1));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_NeverSelectsForbiddenColumns()
    {
        string sql = WsSqlBuilder.Build(BaseQuery());
        string selectList = sql.Substring(0, sql.IndexOf(" FROM SystemIndex", StringComparison.Ordinal));

        foreach (string forbidden in new[] { "System.Message.MessageId", "System.Search.Contents", "System.Search.EntryID" })
        {
            Assert.DoesNotContain(forbidden, selectList, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain(forbidden, WsSqlBuilder.SelectColumns, StringComparer.OrdinalIgnoreCase);
        }

        // MessageId fails in a statement (0x80040E55), and Search.EntryID is not Outlook's id. Search.Contents cannot
        // be selected, but CONTAINS may ask for it.
        Assert.DoesNotContain("System.Message.MessageId", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("System.Search.EntryID", sql, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_NeverEmitsLike_AntiPattern()
    {
        var query = new IndexQuery
        {
            Scope = SyntheticScope,
            Words = Words("factuur betaling"),
            WordLanguage = Language,
            Sender = Words("billing"),
            Recipient = Words("alice"),
            ReceivedOnOrAfterUtc = new DateTime(2026, 7, 1, 0, 0, 0, DateTimeKind.Utc),
            ReceivedBeforeUtc = new DateTime(2026, 7, 20, 0, 0, 0, DateTimeKind.Utc),
            IsRead = false,
            HasAttachments = true,
        };

        string sql = WsSqlBuilder.Build(query);

        // Each of these reads every row, which takes 1 to 10 s.
        Assert.DoesNotContain("LIKE", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("System.ItemPathDisplay LIKE", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("FromAddress =", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("FromAddress='", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("ToAddress =", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("ToAddress='", sql, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AllFilters_ComposeIntoOneStatement()
    {
        var query = new IndexQuery
        {
            Scope = SyntheticScope,
            Words = Words("factuur betaling"),
            WordLanguage = Language,
            Sender = Words("billing"),
            Recipient = Words("alice"),
            ReceivedOnOrAfterUtc = new DateTime(2026, 7, 1, 12, 30, 45, DateTimeKind.Utc),
            ReceivedBeforeUtc = new DateTime(2026, 7, 20, 0, 0, 0, DateTimeKind.Utc),
            IsRead = false,
            HasAttachments = true,
            Top = 100,
        };

        string sql = WsSqlBuilder.Build(query);

        Assert.StartsWith("SELECT TOP 100 ", sql, StringComparison.Ordinal);
        Assert.Contains(Word("factuur") + " AND " + Word("betaling"), sql, StringComparison.Ordinal);
        foreach (string column in WsSqlBuilder.SenderColumns)
        {
            Assert.Contains("CONTAINS(" + column + ", '\"billing*\"', 1031)", sql, StringComparison.Ordinal);
        }

        foreach (string column in WsSqlBuilder.RecipientColumns)
        {
            Assert.Contains("CONTAINS(" + column + ", '\"alice*\"', 1031)", sql, StringComparison.Ordinal);
        }

        Assert.Contains("System.Message.DateReceived >= '2026-07-01 12:30:45'", sql, StringComparison.Ordinal);
        Assert.Contains("System.Message.DateReceived < '2026-07-20 00:00:00'", sql, StringComparison.Ordinal);
        Assert.Contains("System.IsRead=FALSE", sql, StringComparison.Ordinal);
        Assert.Contains("System.Message.HasAttachments=TRUE", sql, StringComparison.Ordinal);
    }

    /// <summary>
    /// The words may stand in the name and in the address: <c>from: "smith example.com"</c>.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_SenderAndRecipientFilters_LookInNamesAndAddresses_WordByWord()
    {
        var query = BaseQuery();
        query.Sender = Words("alice smith");
        query.Recipient = Words("bob");

        string sql = WsSqlBuilder.Build(query);

        static string Any(string word, params string[] columns) =>
            "(" + string.Join(" OR ", columns.Select(c => "CONTAINS(System.Message." + c + ", '\"" + word + "*\"', 1031)")) + ")";
        Assert.Contains(
            " AND " + Any("alice", "FromName", "FromAddress", "SenderName", "SenderAddress")
            + " AND " + Any("smith", "FromName", "FromAddress", "SenderName", "SenderAddress")
            + " AND " + Any("bob", "ToName", "ToAddress", "CcName", "CcAddress", "BccName", "BccAddress"),
            sql,
            StringComparison.Ordinal);
    }

    /// <summary>
    /// An address stands whole in one property, or its pieces stand in the names, as Outlook's own <c>from:</c> asks.
    /// Pieces that may stand anywhere would find Alice's mail from bob@example.com by alice@example.com.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AnAddressInAFilter_StandsWholeInOneProperty_OrItsPiecesInTheNames()
    {
        var query = BaseQuery();
        query.Sender = Words("alice@example.com \"Alice.Smith\"");

        string sql = WsSqlBuilder.Build(query);

        static string Any(string asked, params string[] columns) =>
            "(" + string.Join(" OR ", columns.Select(c => "CONTAINS(System.Message." + c + ", '\"" + asked + "\"')")) + ")";
        string[] all = { "FromName", "FromAddress", "SenderName", "SenderAddress" };
        Assert.Contains(
            " AND " + InFour("(" + Any("alice@example.com*", all) + " OR (" + Any("alice*", "FromName", "SenderName") + " AND "
            + Any("example*", "FromName", "SenderName") + " AND " + Any("com*", "FromName", "SenderName") + "))")
            + " AND " + InFour("(" + Any("Alice Smith", all) + " OR " + Any("Alice.Smith", all) + ")"),
            sql,
            StringComparison.Ordinal);
    }

    /// <summary>
    /// The columns of the sender are joined with OR, inside brackets. Without them the statement would give every mail
    /// of this sender, whatever its words and its date.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_SenderFilter_IsParenthesisedSoItCannotWidenTheStatement()
    {
        var query = BaseQuery();
        query.Sender = Words("example");
        query.ReceivedOnOrAfterUtc = new DateTime(2026, 7, 1, 0, 0, 0, DateTimeKind.Utc);

        string sql = WsSqlBuilder.Build(query);
        string where = sql.Substring(sql.IndexOf(" WHERE ", StringComparison.Ordinal) + 7);

        foreach (string clause in where.Split(new[] { " AND " }, StringSplitOptions.None))
        {
            if (clause.IndexOf(" OR ", StringComparison.Ordinal) >= 0)
            {
                Assert.StartsWith("(", clause.Trim(), StringComparison.Ordinal);
            }
        }

        Assert.Contains("System.Message.DateReceived >= '2026-07-01 00:00:00'", sql, StringComparison.Ordinal);
    }

    /// <summary>
    /// What a person types stays inside its quotes: a single quote is doubled, and other marks come along only between
    /// letters.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_WhatIsTyped_NeverLeavesItsLiteral()
    {
        foreach ((string typed, string condition) in new[]
        {
            ("fac;DROP TABLE x", InFour("((" + Asked("fac*") + " AND " + Asked("DROP*") + ") OR " + Asked("fac;DROP*") + ")") + " AND " + Word("TABLE")),
            ("a')--b", "(((" + Word("a") + " AND " + Word("b") + ") OR (CONTAINS(#G0, '\"a'')--b*\"', 1031) OR CONTAINS(#G0, '\"a\u2019)--b*\"', 1031))) OR "),
            ("fac\"tuur", Word("fac") + " AND " + Word("tuur")),
            ("*factuur", Word("factuur")),
        })
        {
            var query = BaseQuery();
            query.Words = Words(typed);
            Assert.Contains("' AND " + condition, WsSqlBuilder.Build(query), StringComparison.Ordinal);
        }
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("file:///c:/temp")]
    [InlineData("csc://{S-1-5-21-1}/x")]
    [InlineData("/alice@example.com/Inbox")]
    [InlineData("")]
    public void Build_RejectsNonMapiScope(string scope)
    {
        var query = BaseQuery();
        query.Scope = scope;

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    // ------------------------------------------------- what stands between quotes

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EscapesSingleQuotesInTheScope_InsteadOfThrowing()
    {
        // A folder may be called O'Brien. A single quote by itself is an error there (0x80040E14), in a scope and in a
        // folder path, so it is doubled.
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/store($ab12)/0/O'Brien";

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("SCOPE='mapi16://{sid}/store($ab12)/0/O''Brien'", sql, StringComparison.Ordinal);
        // Once, and not once more.
        Assert.DoesNotContain("O'''Brien", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EscapesSingleQuotesInTheFolderPathLiteral()
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/store($ab12)/0/O'Brien";
        query.FolderPathsAnyOf = new[] { "/store/O'Brien" };

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.ItemFolderPathDisplay='/store/O''Brien'", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_LeavesEveryOtherCharacterLiteralUnderEquality()
    {
        // With '=' these characters are what they are, and a space has to stay a space: %20 finds nothing.
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/store($ab12)/0/Sent Items";
        query.FolderPathsAnyOf = new[] { "/store/A_b%c [d] {e} \"f\" Sent Items" };

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.ItemFolderPathDisplay='/store/A_b%c [d] {e} \"f\" Sent Items'", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("%20", sql, StringComparison.Ordinal);
        Assert.Contains("SCOPE='mapi16://{sid}/store($ab12)/0/Sent Items'", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_RejectsControlCharactersInTheScope()
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/store" + (char)7 + "bell";

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    // ------------------------------- a folder without those below it

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EmitsFolderPathEquality_NotDirectory_ForANonRecursiveScope()
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/alice@example.com($ab12)/0/Inbox";
        query.FolderPathsAnyOf = new[] { "/alice@example.com/Inbox" };

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("SCOPE='mapi16://{sid}/alice@example.com($ab12)/0/Inbox'", sql, StringComparison.Ordinal);
        Assert.Contains("System.ItemFolderPathDisplay='/alice@example.com/Inbox'", sql, StringComparison.Ordinal);

        // DIRECTORY= is as narrow and as fast, but gives no attachments: 41% of the rows of one real folder.
        Assert.DoesNotContain("DIRECTORY", sql, StringComparison.OrdinalIgnoreCase);
        // No condition on the kind either, so attachments of every kind are found: they have the folder path of their
        // mail.
        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_OrsMultipleFolderPaths_ForAFlatDelegateSubtree()
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/host@example.com($ab12)/1/Someone Else";
        query.FolderPathsAnyOf = new[]
        {
            "/host@example.com/Someone Else/Inbox",
            "/host@example.com/Someone Else/20251015",
        };

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains(
            "(System.ItemFolderPathDisplay='/host@example.com/Someone Else/Inbox' "
            + "OR System.ItemFolderPathDisplay='/host@example.com/Someone Else/20251015')",
            sql,
            StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_CollapsesDuplicateFolderPaths()
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/host@example.com($ab12)/1/Someone Else";
        query.FolderPathsAnyOf = new[]
        {
            "/host@example.com/Someone Else/Conflicts",
            "/host@example.com/Someone Else/conflicts",
        };

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.ItemFolderPathDisplay='/host@example.com/Someone Else/Conflicts'", sql, StringComparison.Ordinal);
        Assert.DoesNotContain(" OR System.ItemFolderPathDisplay=", sql, StringComparison.Ordinal);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("alice@example.com/Inbox")] // no leading slash
    [InlineData("")]
    [InlineData("   ")]
    public void Build_RejectsMalformedFolderPaths(string path)
    {
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/alice@example.com($ab12)/0/Inbox";
        query.FolderPathsAnyOf = new[] { path };

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_RefusesAnOverlongFolderPathOrSet()
    {
        // Windows ran 95 folder paths and failed at 100 ("Catastrophic failure", 0x8000FFFF). A caller asks for a wider
        // folder long before that; this is the last stop.
        const string scope = "mapi16://{sid}/host@example.com($ab12)/1/Someone Else";
        static string[] Paths(int count) => Enumerable.Range(0, count).Select(i => "/host@example.com/Someone Else/f" + i).ToArray();

        Assert.True(Runs(new IndexQuery { Scope = scope, FolderPathsAnyOf = Paths(80) }, false));
        Assert.False(Runs(new IndexQuery { Scope = scope, FolderPathsAnyOf = Paths(95) }, false));
        Assert.Contains("f79'", WsSqlBuilder.BuildFolderScopeExistenceProbe(scope, Paths(80)), StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.BuildFolderScopeExistenceProbe(scope, Paths(95)));
    }

    [Fact]
    public void FolderScopeExistenceProbe_CarriesNoSearchFilters()
    {
        // It asks whether the folder is in the index, not whether the search finds anything there.
        string sql = WsSqlBuilder.BuildFolderScopeExistenceProbe(
            "mapi16://{sid}/host@example.com($ab12)/1/Someone Else",
            new[] { "/host@example.com/Someone Else/Inbox" });

        Assert.Contains("SELECT TOP 1 System.ItemUrl", sql, StringComparison.Ordinal);
        Assert.Contains("SCOPE='mapi16://{sid}/host@example.com($ab12)/1/Someone Else'", sql, StringComparison.Ordinal);
        Assert.Contains("System.ItemFolderPathDisplay='/host@example.com/Someone Else/Inbox'", sql, StringComparison.Ordinal);

        // Nor by kind: a folder with only meeting requests is there too.
        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
        Assert.DoesNotContain("CONTAINS", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("DateReceived", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("ORDER BY", sql, StringComparison.Ordinal);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(5001)]
    public void Build_RejectsTopOutOfRange(int top)
    {
        var query = BaseQuery();
        query.Top = top;

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_RejectsInvertedDateRange()
    {
        var query = BaseQuery();
        query.ReceivedOnOrAfterUtc = new DateTime(2026, 7, 20, 0, 0, 0, DateTimeKind.Utc);
        query.ReceivedBeforeUtc = new DateTime(2026, 7, 1, 0, 0, 0, DateTimeKind.Utc);

        Assert.Throws<ArgumentException>(() => WsSqlBuilder.Build(query));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_NoAggregatesOrJoinsEverEmitted()
    {
        string sql = WsSqlBuilder.Build(BaseQuery());

        Assert.DoesNotContain("COUNT(", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(" JOIN ", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("GROUP BY", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("DISTINCT", sql, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void BuildNewestReceivedProbe_ShapesWithAndWithoutScope()
    {
        DateTime now = new(2026, 12, 29, 4, 5, 6, DateTimeKind.Utc);
        string unscoped = WsSqlBuilder.BuildNewestReceivedProbe(null, now);
        Assert.Equal(
            "SELECT TOP 1 System.Message.DateReceived FROM SystemIndex WHERE System.Kind='email' AND System.Message.DateReceived < '2026-12-29 04:05:06' "
            + "ORDER BY System.Message.DateReceived DESC",
            unscoped);

        string scoped = WsSqlBuilder.BuildNewestReceivedProbe(SyntheticScope, now);
        Assert.Contains($"SCOPE='{SyntheticScope}' AND System.Kind='email'", scoped, StringComparison.Ordinal);
    }

    [Fact]
    public void BuildScopeExistenceProbe_ValidatesScope()
    {
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.BuildScopeExistenceProbe("file:///x"));
        Assert.Equal(
            $"SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE SCOPE='{SyntheticScope}/1'",
            WsSqlBuilder.BuildScopeExistenceProbe(SyntheticScope + "/1"));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(100001)]
    public void BuildStoreDiscoverySample_RejectsOutOfRange(int top)
    {
        Assert.Throws<ArgumentException>(() => WsSqlBuilder.BuildStoreDiscoverySample(top));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_TreatsUnspecifiedDateKindAsUtc()
    {
        var query = BaseQuery();
        query.ReceivedOnOrAfterUtc = new DateTime(2026, 7, 1, 6, 0, 0, DateTimeKind.Unspecified);

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.Message.DateReceived >= '2026-07-01 06:00:00'", sql, StringComparison.Ordinal);
    }
}
