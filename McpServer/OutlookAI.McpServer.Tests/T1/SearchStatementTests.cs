// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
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
        new IndexSearchService(index, () => 1036).Search(Query("invoice"));
        Assert.Contains("CONTAINS(#G0, '\"invoice*\"', 1036)", Assert.Single(index.Asked), StringComparison.Ordinal);
    }

    /// <summary>The system's language, and never 0: that would make Windows take another one.</summary>
    [Fact]
    public void WithoutOne_AServiceAsksInTheLanguageOfThisPc()
    {
        Assert.True(SearchLanguage.OfThisPc() > 0);

        Empty index = new();
        new IndexSearchService(index).Search(Query("invoice"));
        Assert.Contains(
            "CONTAINS(#G0, '\"invoice*\"', " + SearchLanguage.OfThisPc().ToString(System.Globalization.CultureInfo.InvariantCulture) + ")",
            Assert.Single(index.Asked), StringComparison.Ordinal);
    }

    [Fact]
    public void AQueryThatNamesALanguage_KeepsIt()
    {
        Empty index = new();
        IndexQuery query = Query("invoice");
        query.WordLanguage = 1043;
        new IndexSearchService(index, () => 1036).Search(query);
        Assert.Contains(", 1043)", Assert.Single(index.Asked), StringComparison.Ordinal);
        Assert.DoesNotContain(", 1036)", index.Asked[0], StringComparison.Ordinal);
    }

    /// <summary>
    /// Windows takes a statement or refuses it whole. One it refuses makes no short answer: the search says so, and does not
    /// ask again for less.
    /// </summary>
    [Fact]
    public void AStatementThatWindowsRefuses_IsNoAnswer_AndIsNotAskedAgainForLess()
    {
        Exception refusal = new COMException("One or more errors occurred during processing of command.", unchecked((int)0x80040E14));
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice", Noon.AddDays(-2));
        world.Put(inbox, "invoice of this minute");
        world.Before = (step, _) =>
        {
            if (step == "search")
            {
                throw refusal;
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service);
        Assert.Equal("notChecked", refused.Refusal.Reason);
        Assert.Contains(refusal.Message, refused.Message, StringComparison.Ordinal);
        Assert.Equal(1, world.Times("search"));

        // As the other way into the index gives a refusal that Windows calls an invalid argument. It is no mistake of who asked.
        refusal = new ArgumentException("Value does not fall within the expected range.");
        refused = Refused(service);
        Assert.Equal("notChecked", refused.Refusal.Reason);
        Assert.Contains(refusal.Message, refused.Message, StringComparison.Ordinal);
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
    /// A folder of a shared mailbox is asked for by the paths of all folders below it, and Windows takes only so many conditions.
    /// </summary>
    [Fact]
    public void ALongListOfFolders_GivesWayToManyWords_AndMailInAnotherFolderIsNoHitAllTheSame()
    {
        SearchWorld world = new();
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        Folder projects = sales.Holding(world, "Projects", 1);
        for (int i = 1; i <= 30; i++)
        {
            sales.Holding(world, "Projects/Year " + i, 0);
        }

        world.PutIndexed(sales["Projects/Year 7"], "invoice of a project", Noon.AddDays(-2));
        world.PutIndexed(sales.Holding(world, "Elsewhere", 1), "invoice in another folder", Noon.AddDays(-2));
        using MailService service = world.Service();
        SearchRequest request = Request(folderId: projects.Id);
        Assert.Equal(new[] { "invoice of a project" }, Subjects(service.Search(request)));
        Assert.Contains("/Sales/Year 7'", world.Searched[^1], StringComparison.Ordinal);

        request.Query = string.Join(" ", Enumerable.Repeat(Word, 70));
        Assert.Equal(new[] { "invoice of a project" }, Subjects(service.Search(request)));
        Assert.DoesNotContain("System.ItemFolderPathDisplay", world.Searched[^1], StringComparison.Ordinal);
    }

    /// <summary>
    /// An attachment's own row has the name of the file for a subject, so a search of subjects could bring in every mail with a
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
