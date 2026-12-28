using System.Text.RegularExpressions;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1 shape tests for the WS-SQL builder, including the v3.MD section-12 anti-patterns as
/// NEGATIVE tests: no LIKE on System.ItemPathDisplay, never SELECT System.Message.MessageId
/// / System.Search.Contents / System.Search.EntryID, no CONTAINS('*'), mapi-only SCOPE,
/// index-backed sender/recipient shapes (per-column CONTAINS - Phase-1 probes measured
/// =/LIKE on address columns at 1-10 s property-scan cost).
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

    /// <summary>Not a number any of these machines has by itself, so that one that appears is the one handed over.</summary>
    private const int Language = 1031;

    private static SearchWords Words(string typed) => SearchWords.Parse(typed, "query")!;

    /// <summary>What stands before every condition when the words are looked for everywhere.</summary>
    private static readonly string Group = "WITH (" + string.Join(", ", WsSqlBuilder.SearchedColumns) + ") AS #G0 ";

    /// <summary>Everything after FROM SystemIndex WHERE - System.Kind is a legal SELECT column.</summary>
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
        Assert.StartsWith(Group + $"SCOPE='{SyntheticScope}' AND " + InTwo(Forms("factuur")) + " ORDER BY", WhereClause(sql), StringComparison.Ordinal);

        // Soak fix 16: under a mapi SCOPE the default (attachment-bearing) shape emits NO
        // Kind predicate at all. An attachment-content row carries the ATTACHMENT's kind,
        // so 'document' dropped 22.6% of them (picture / communication / calendar / music
        // / video); IndexRowFilter decides admission on the URL after the rows come back.
        // (System.Kind stays in the SELECT list - it is the filter's input.)
        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
        Assert.EndsWith(" ORDER BY System.Message.DateReceived DESC", sql, StringComparison.Ordinal);
    }

    // --------------------------------------------- search_in scopes (D40 / SF-6, user 2026-07-26)

    [Fact]
    public void Build_DefaultSearchIn_IsEverywhere()
    {
        Assert.Equal(SearchIn.Everywhere, new IndexQuery().SearchIn);
        Assert.Equal(SearchIn.Everywhere, SearchInValues.Default);
    }

    /// <summary>
    /// The seventeen properties are Outlook's own, read out of the statement its search box sends (question 260). One that
    /// falls out of the list is mail the box shows and this search misses, and no other test would see it.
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
        // SF-6 (measured 2026-07-26): a bare CONTAINS('term') searches
        // System.Search.Contents alone - the contents stream carries no subject text, so
        // mail whose term appears only in the subject was invisible (~3.4% of items
        // store-wide; the 140-item monitoring alert population was the discovery case).
        // Every condition must name where it looks.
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
        // Text was the contents alone until the review of 2026-12-28. A mail's own row has the text of its attachments in a
        // property of its own, so without attachment hits a word in an attachment found nothing.
        var query = BaseQuery();
        query.SearchIn = searchIn;
        query.Words = Words("balans energie");

        string sql = WsSqlBuilder.Build(query);

        Assert.EndsWith(
            " AND " + InTwo(condition.Replace("{0}", "\"balans*\" OR FORMSOF(INFLECTIONAL,\"balans\")", StringComparison.Ordinal)) + " AND "
            + InTwo(condition.Replace("{0}", "\"energie*\" OR FORMSOF(INFLECTIONAL,\"energie\")", StringComparison.Ordinal)) + " ORDER BY System.Message.DateReceived DESC",
            sql,
            StringComparison.Ordinal);
        Assert.DoesNotContain("WITH (", sql, StringComparison.Ordinal);
        Assert.DoesNotContain(other, sql, StringComparison.Ordinal);
    }

    /// <summary>
    /// One CONTAINS a word (soak fix 13): two words in one CONTAINS over one column missed the mail with one of them in
    /// the subject and the other in the text.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EveryWordIsAskedByItself_SoTheWordsMayStandApart()
    {
        var query = BaseQuery();
        query.Words = Words("factuur betaling \"laatste herinnering\"");

        Assert.Contains(
            " AND " + InTwo(Forms("factuur")) + " AND " + InTwo(Forms("betaling")) + " AND CONTAINS(#G0, '\"laatste herinnering\"', 1031) ORDER BY",
            WsSqlBuilder.Build(query),
            StringComparison.Ordinal);
    }

    /// <summary>A word that marks cut: its pieces, or the word as typed, in brackets so that the OR cannot widen the statement.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AWordWithAMark_AsksItsPiecesOrItself()
    {
        var query = BaseQuery();
        query.Words = Words("o'brien.txt walnut");

        Assert.Contains(
            " AND " + InThree("((" + Forms("o") + " AND " + Forms("brien") + " AND " + Forms("txt") + ") OR CONTAINS(#G0, '\"o''brien.txt*\"'))")
            + " AND " + InTwo(Forms("walnut")) + " ORDER BY",
            WsSqlBuilder.Build(query),
            StringComparison.Ordinal);
    }

    /// <summary>
    /// The group stands before every condition, the kinds of a search without a scope included: Windows Search refuses it
    /// anywhere else.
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
    /// The language decides which forms a word has, and where Windows cuts one with a digit, an underscore or a mark
    /// (question 260, guest-q8-language-numbers.txt). Words in quotes have neither and are asked once; the others in the
    /// language handed over and without one, and what can be cut in English as well.
    /// </summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("\"annual report\"", "CONTAINS(#G0, '\"annual report\"')", 1)]
    [InlineData("invoice", "CONTAINS(#G0, '\"invoice*\" OR FORMSOF(INFLECTIONAL,\"invoice\")')", 2)]
    [InlineData("3.5", "CONTAINS(#G0, '\"3.5*\"')", 3)]
    [InlineData("2026", "CONTAINS(#G0, '\"2026*\"')", 3)]
    [InlineData("part_number", "CONTAINS(#G0, '\"part_number*\"')", 3)]
    [InlineData("\"zebra-finch\"", "(CONTAINS(#G0, '\"zebra finch\"') OR CONTAINS(#G0, '\"zebra-finch\"'))", 3)]
    public void Build_AsksInAsManyLanguagesAsAWordDependsOn(string typed, string condition, int languages)
    {
        var query = BaseQuery();
        query.Words = Words(typed);
        string asked = languages switch { 1 => In(Language, condition), 2 => InTwo(condition), _ => InThree(condition) };
        Assert.Contains("' AND " + asked + " ORDER BY", WsSqlBuilder.Build(query), StringComparison.Ordinal);

        // English is asked once where it is the language handed over.
        query.WordLanguage = 1033;
        asked = languages == 1 ? In(1033, condition) : "(" + In(1033, condition) + " OR " + condition + ")";
        Assert.Contains("' AND " + asked + " ORDER BY", WsSqlBuilder.Build(query), StringComparison.Ordinal);
    }

    /// <summary>The index is asked for the other forms of a word, piece by piece, and never of one in quotes or with a digit.</summary>
    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData("invoices", "invoices")]
    [InlineData("invoices*", "invoices")]
    [InlineData("O'Brien", "O|Brien")]
    [InlineData("factuur-2026", "factuur")]
    [InlineData("part_number", "")]
    [InlineData("\"annual report\"", "")]
    public void Build_AWordOfLetters_IsAskedInItsOtherForms(string typed, string formsOf)
    {
        var query = BaseQuery();
        query.Words = Words(typed);

        IEnumerable<string> asked = Regex.Matches(WsSqlBuilder.Build(query), "FORMSOF\\(INFLECTIONAL,\"([^\"]*)\"\\)").Select(one => one.Groups[1].Value);
        Assert.Equal(formsOf, string.Join("|", asked.Distinct()));
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_PeopleAreAskedInTheSameLanguages_AndANameHasNoOtherForms()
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
        Assert.Equal(22, CountOccurrences(sql, "CONTAINS("));
    }

    /// <summary>Without a number Windows takes the user's regional format, and 0 is another language again: neither goes by itself.</summary>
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

    /// <summary>A word outside quotes: by its beginning or by another form of it.</summary>
    private static string Forms(string word) => "CONTAINS(#G0, '\"" + word + "*\" OR FORMSOF(INFLECTIONAL,\"" + word + "\")')";

    private static string In(int language, string condition) => condition.Replace("')", "', " + language + ")", StringComparison.Ordinal);

    /// <summary>A condition written without a language, as a word of letters is asked.</summary>
    private static string InTwo(string condition) => "(" + In(Language, condition) + " OR " + condition + ")";

    /// <summary>A condition written without a language, as a word with a digit or a mark is asked.</summary>
    private static string InThree(string condition) => "(" + In(Language, condition) + " OR " + condition + " OR " + In(1033, condition) + ")";

    // --------------------------------------------- how much one statement may ask

    /// <summary>
    /// Windows answers "Catastrophic failure" to a statement whose conditions lie a hundred deep, which 99 words, 95 with
    /// four filters, 97 words with a mark, or 60 words with 40 folder paths came to on a PC. Each of those is refused here
    /// before it is sent, with something to do.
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
    [InlineData(40, true, true, 0)] // Nine conditions each, for the three languages.
    [InlineData(30, false, false, 40)]
    [InlineData(20, true, false, 60)]
    public void Build_AsManyWordsAsAnybodyTypes_AreAsked(int words, bool filters, bool marked, int folders)
    {
        Assert.Contains("word" + (words - 1) + "x", WsSqlBuilder.Build(Long(words, filters, marked, folders)), StringComparison.Ordinal);
    }

    /// <summary>A search that ran is asked again with one condition more, and may not fail then.</summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AStatementThatRuns_AlsoRunsWithTheOrderKey()
    {
        int most = Enumerable.Range(1, 200).TakeWhile(words => Runs(Long(words, false, false, 0), false)).Last();
        Assert.InRange(most, 80, 98);
        Assert.True(Runs(Long(most, false, false, 0), true));
        Assert.False(Runs(Long(most + 1, false, false, 0), false));

        // One word that marks cut into as many pieces is no way around it.
        var link = BaseQuery();
        link.Words = Words(string.Join("/", Enumerable.Repeat("page", 98)));
        Assert.False(Runs(link, false));
    }

    /// <summary>How deep conditions lie counts, not how many stand side by side: a name is looked for in six properties.</summary>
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
    [InlineData("subject_and_body", SearchIn.Everywhere)] // The default's name until 2026-12.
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
    public void SearchInValues_WireNames_RoundTrip()
    {
        Assert.Equal(new[] { "everywhere", "subject", "body" }, SearchInValues.WireNames);
        foreach (string wireName in SearchInValues.WireNames)
        {
            Assert.Equal(wireName, SearchInValues.ToWireName(SearchInValues.Parse(wireName)));
        }
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_MailKindOnly_IsTheOnlyShapeThatStillNarrowsByKind()
    {
        // The store-DISCOVERY probe, and nothing else. It used to be what `search` emitted
        // when include_attachment_hits was false, which is how message-level meeting
        // requests were dropped from searches while the sweep beside them returned all of
        // them (gap B3). Discovery keeps it because it needs a row it is certain is mail in
        // order to read a store prefix off it.
        var query = BaseQuery();
        query.Kinds = KindFilter.MailKindOnly;

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("System.Kind='email'", sql, StringComparison.Ordinal);
        Assert.DoesNotContain("System.Kind='document'", sql, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_AttachmentsOnly_EmitsNoKindPredicateUnderAScope()
    {
        // attachment_hits_only used to mean Kind='document', which is exactly the filter
        // that dropped 710 of 3,100 attachment rows. It now means "every /at= row",
        // decided by IndexRowFilter.
        var query = BaseQuery();
        query.Kinds = KindFilter.AttachmentsOnly;

        string sql = WsSqlBuilder.Build(query);

        Assert.DoesNotContain("System.Kind=", WhereClause(sql), StringComparison.Ordinal);
    }

    /// <summary>
    /// Gap C2, then gap B3: no SEARCH shape narrows by kind any more, and this is the shape
    /// `search` emits when attachment hits are excluded as well as the one `thread` uses.
    /// Under a mapi SCOPE the namespace is the guard; unscoped, the enumerated kind list
    /// keeps the provider selective and IndexRowFilter is the correctness guarantee in both
    /// cases.
    /// <para>
    /// THIS ASSERTION CHANGED with B3 and the change is the decision: the same call used to
    /// emit <c>System.Kind='email'</c>, so a meeting request in the searched folder never
    /// reached the post-filter at all.
    /// </para>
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
        // With no SCOPE there is no namespace fence, so the provider still gets a kind
        // list - the measured union of message-level and attachment-row kinds.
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

        foreach (string forbidden in WsSqlBuilder.ForbiddenSelectColumns)
        {
            Assert.DoesNotContain(forbidden, selectList, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain(forbidden, WsSqlBuilder.SelectColumns, StringComparer.OrdinalIgnoreCase);
        }

        // MessageId and Search.EntryID are unusable anywhere (0x80040E55 / not a MAPI id);
        // Search.Contents is the one forbidden SELECT column that IS a legal CONTAINS
        // target - and since D40 the default term predicate queries it by name.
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

        // The 9-10 s property-scan anti-patterns (v3.MD sections 5/12 + Phase-1 probes).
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
        Assert.Contains(InTwo(Forms("factuur")) + " AND " + InTwo(Forms("betaling")), sql, StringComparison.Ordinal);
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
    /// The filters read names and addresses, and the words of one may stand in both: <c>from: "smith example.com"</c>
    /// (gap B1, where the filter read the address alone and a name found nothing).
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
    /// Pieces free over names and addresses would find Alice's mail from bob@example.com by alice@example.com.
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
            " AND " + InThree("(" + Any("alice@example.com*", all) + " OR (" + Any("alice*", "FromName", "SenderName") + " AND "
            + Any("example*", "FromName", "SenderName") + " AND " + Any("com*", "FromName", "SenderName") + "))")
            + " AND " + InThree("(" + Any("Alice Smith", all) + " OR " + Any("Alice.Smith", all) + ")"),
            sql,
            StringComparison.Ordinal);
    }

    /// <summary>
    /// The sender columns are ORed with each other and ANDed with everything else: an
    /// OR that escaped its own parentheses would widen the whole statement to "any mail from
    /// this sender", dropping the term and date bounds - the over-return that looks like a
    /// recall fix and is a correctness bug.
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
    /// Whatever is typed stays inside its literal: a quote is doubled and marks reach the statement only between letters.
    /// </summary>
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_WhatIsTyped_NeverLeavesItsLiteral()
    {
        foreach ((string typed, string condition) in new[]
        {
            ("fac;DROP TABLE x", InThree("((" + Forms("fac") + " AND " + Forms("DROP") + ") OR CONTAINS(#G0, '\"fac;DROP*\"'))") + " AND " + InTwo(Forms("TABLE"))),
            ("a')--b", "(((" + In(Language, Forms("a") + " AND " + Forms("b")) + ") OR CONTAINS(#G0, '\"a'')--b*\"', 1031)) OR "),
            ("fac\"tuur", InTwo(Forms("fac")) + " AND " + InTwo(Forms("tuur"))),
            ("*factuur", InTwo(Forms("factuur"))),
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

    // ------------------------------------------------- escaping (soak fix 15, item 3)

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void Build_EscapesSingleQuotesInTheScope_InsteadOfThrowing()
    {
        // Was: ValidateScope THREW on any scope containing an apostrophe, which made a
        // folder named O'Brien un-searchable by hard exception. Measured rule: a raw '
        // is a syntax error (0x80040E14) in BOTH literal positions and '' parses in
        // both, so doubling is the fix.
        var query = BaseQuery();
        query.Scope = "mapi16://{sid}/store($ab12)/0/O'Brien";

        string sql = WsSqlBuilder.Build(query);

        Assert.Contains("SCOPE='mapi16://{sid}/store($ab12)/0/O''Brien'", sql, StringComparison.Ordinal);
        // Exactly one doubled quote - the literal is not double-escaped.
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
        // Proved live: '=' is not LIKE - '%', '_', '[', ']', '{', '}', '"' are literal,
        // and a space must stay a space (%20 matches nothing, because the MAPI handler
        // already URL-encoded its URLs at index time).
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

    // ------------------------------- non-recursive folder predicate (soak fix 15, item 4)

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

        // DIRECTORY= is shallow AND fast but returns ZERO Kind='document' rows - it drops
        // every attachment-content hit (41% of one real folder's rows). Never emitted.
        Assert.DoesNotContain("DIRECTORY", sql, StringComparison.OrdinalIgnoreCase);
        // ...and no Kind filter either, so attachment rows of EVERY kind survive the
        // narrowing (they inherit the parent's folder display path).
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
        // MEASURED: the provider executes a 95-literal OR-set and FAILS OUTRIGHT
        // ("Catastrophic failure", 0x8000FFFF) at 100. The builder's ceiling is the
        // last-resort guard; callers widen long before it.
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
        // The C7 guard must answer "does this folder scope resolve", never "does the
        // search match" - so it carries no term, date or sender predicate.
        string sql = WsSqlBuilder.BuildFolderScopeExistenceProbe(
            "mapi16://{sid}/host@example.com($ab12)/1/Someone Else",
            new[] { "/host@example.com/Someone Else/Inbox" });

        Assert.Contains("SELECT TOP 1 System.ItemUrl", sql, StringComparison.Ordinal);
        Assert.Contains("SCOPE='mapi16://{sid}/host@example.com($ab12)/1/Someone Else'", sql, StringComparison.Ordinal);
        Assert.Contains("System.ItemFolderPathDisplay='/host@example.com/Someone Else/Inbox'", sql, StringComparison.Ordinal);

        // No kind filter: the question is "does this folder scope resolve", and a folder
        // holding only meeting requests resolves just as well as one holding mail.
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
    public void BuildNewestReceivedProbe_ShapesWithAndWithoutScope()
    {
        string unscoped = WsSqlBuilder.BuildNewestReceivedProbe(null);
        Assert.Equal(
            "SELECT TOP 1 System.Message.DateReceived FROM SystemIndex WHERE System.Kind='email' ORDER BY System.Message.DateReceived DESC",
            unscoped);

        string scoped = WsSqlBuilder.BuildNewestReceivedProbe(SyntheticScope);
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
