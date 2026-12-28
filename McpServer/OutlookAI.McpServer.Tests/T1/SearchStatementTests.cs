using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What of a search reaches the index: the language its words are asked in, no more words than Windows takes, and only the
/// rows the caller means. The statement itself is <see cref="WsSqlBuilderTests"/>' subject.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SearchStatementTests
{
    private const string Scope = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($1a2b)";

    /// <summary>An index with nothing in it that keeps what it was asked.</summary>
    private sealed class Empty : IIndexClient
    {
        internal List<string> Asked { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Asked.Add(sql);
            return Array.Empty<IReadOnlyDictionary<string, object?>>();
        }
    }

    private static IndexQuery Query(string words) => new() { Scope = Scope, Words = SearchWords.Parse(words, "query") };

    [Fact]
    public void AService_AsksInTheLanguageItIsGiven()
    {
        Empty index = new();
        new IndexSearchService(index, null, () => 1036).Search(Query("invoice"));
        Assert.Contains("CONTAINS(#G0, '\"invoice*\"', 1036)", Assert.Single(index.Asked), StringComparison.Ordinal);
    }

    /// <summary>The system's language, and never 0 or no number: either would make Windows take another one.</summary>
    [Fact]
    public void WithoutOne_AServiceAsksInTheLanguageOfThisPc()
    {
        Assert.True(SearchLanguage.OfThisPc() > 0);

        Empty index = new();
        new IndexSearchService(index).Search(Query("invoice"));
        Assert.Contains(
            "'\"invoice*\"', " + SearchLanguage.OfThisPc().ToString(System.Globalization.CultureInfo.InvariantCulture) + ")",
            Assert.Single(index.Asked), StringComparison.Ordinal);
    }

    [Fact]
    public void AQueryThatNamesALanguage_KeepsIt()
    {
        Empty index = new();
        IndexQuery query = Query("invoice");
        query.WordLanguage = 1043;
        new IndexSearchService(index, null, () => 1036).Search(query);
        Assert.Contains(", 1043)", Assert.Single(index.Asked), StringComparison.Ordinal);
    }

    [Fact]
    public void MoreWordsThanWindowsTakes_AreRefusedBeforeAnythingIsCountedOrAsked()
    {
        SearchWorld world = OneDataFile(out _);
        using MailService service = world.Service();
        SearchRequest request = Request();
        request.Query = string.Join(" ", Enumerable.Repeat(Word, 120));

        ArgumentException refused = Assert.Throws<ArgumentException>(() => service.Search(request));

        Assert.Contains("fewer words", refused.Message, StringComparison.Ordinal);
        Assert.Equal((0, 0, 0, 0), (world.Times("sweep"), world.Times("folders"), world.Times("count"), world.Times("search")));
    }

    /// <summary>
    /// An attachment's own row has the name of the file for a subject, so a search of subjects brought in every mail with a
    /// file of that name. Outlook's subject: does not, and neither does the check of new mail.
    /// </summary>
    [Fact]
    public void ASearchOfSubjects_HasNoAttachmentForAHit()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Mail mail = world.PutIndexed(inbox, "about something else", Noon.AddDays(-2));
        inbox.AttachmentsInIndex.Add(new AttachmentText(mail, "invoice.pdf", "document"));
        using MailService service = world.Service();

        Assert.True(Assert.Single(service.Search(Request()).Hits).IsAttachmentHit);

        SearchRequest subjects = Request();
        subjects.SearchIn = SearchIn.SubjectOnly;
        Assert.Empty(service.Search(subjects).Hits);
    }

    /// <summary>A search of the text looks in attachments as well, and says so where new mail has one that was not read.</summary>
    [Theory]
    [InlineData(SearchIn.Everywhere, true)]
    [InlineData(SearchIn.BodyOnly, true)]
    [InlineData(SearchIn.SubjectOnly, false)]
    public void NewMailWithAnAttachment_IsMentioned_WhereItsTextWasAskedFor(SearchIn searchIn, bool mentioned)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.Put(inbox, "something of this minute", attachments: true);
        using MailService service = world.Service();
        SearchRequest request = Request();
        request.SearchIn = searchIn;

        Assert.Equal(mentioned, service.Search(request).Advice?.Any(a => a.Contains("attachment", StringComparison.Ordinal)) == true);
    }
}
