// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A search of one folder gives that folder's mail. The folder is known by its id, and the index knows folders by their paths, in a
/// shared mailbox by their bare names: so what is asked of the index, and what may be a hit, comes from the folders with those ids.
/// Where two folders are one in the index, the answer says so.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FoldersAskedForTests
{
    private const string Alice = "alice@example.com";

    private static readonly Regex PathsAsked = new("System\\.ItemFolderPathDisplay='((?:[^']|'')*)'", RegexOptions.CultureInvariant);

    /// <summary>A shared mailbox with an Inbox, in the account that opened it.</summary>
    private static SearchWorld WithSales(out Mailbox sales, string name = "Sales")
    {
        SearchWorld world = new();
        Mailbox account = world.Account(Alice, "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        sales = world.Shared(name, "AA20", account);
        sales.Holding(world, "Inbox", 3);
        return world;
    }

    private static SearchRequest Alone(Folder folder)
    {
        SearchRequest request = Request(folderId: folder.Id);
        request.IncludeSubfolders = false;
        return request;
    }

    /// <summary>The server has of this mailbox what stands on this PC: an answer that does not know it says so.</summary>
    private static void AllIsHere(SearchWorld world, Mailbox mailbox) =>
        world.Servers[mailbox.Name] = mailbox.Folders.ToDictionary(f => f.Path, f => (long)f.InOutlook.Count);

    /// <summary>The folders the last search of the index was bound to, as it writes them below the account.</summary>
    private static List<string> AskedOfTheIndex(SearchWorld world) =>
        PathsAsked.Matches(world.Searched[^1]).Select(m => m.Groups[1].Value["/alice@example.com/".Length..]).ToList();

    // ============================================================ where a folder stands is not known

    /// <summary>Outlook is asked where the folder stands before the search, and again for the comparison (0: it fails both times).</summary>
    [Theory]
    [InlineData(1)]
    [InlineData(1, "Orders")]
    [InlineData(2)]
    [InlineData(2, "Orders")]
    [InlineData(0)]
    [InlineData(0, "Orders")]
    public void AFolderOfWhichOutlookDoesNotSayWhereItStands_IsNeverSearchedAsAnother(int failing, params string[] namesGiven)
    {
        // Without a name it would be the whole mailbox, and with one of the two it is another folder.
        SearchWorld world = new();
        Mailbox account = world.Account(Alice, "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Folder asked = account.Holding(world, "Projects/Orders", 3);
        world.PutIndexed(account.Holding(world, "Orders", 2), "invoice of another folder", Noon.AddDays(-2));
        world.Before = (step, nth) =>
        {
            if (step == "describe")
            {
                asked.NamesGiven = failing == 0 || nth == failing ? namesGiven : null;
            }
        };
        using MailService service = world.Service();

        SearchRefusedException refused = Refused(service, Request(folderId: asked.Id));

        Assert.Contains("Outlook does not say where this folder stands in its mailbox.", refused.Message, StringComparison.Ordinal);
        Assert.Empty(world.Searched);

        // The top of the mailbox has no names either, and it is known.
        string top = OutlookIds.FolderIdFromEntryId(TestFolders.RootEntryId(Alice))!;
        Assert.Equal(new[] { "invoice of another folder" }, Subjects(service.Search(Request(folderId: top))));
    }

    [Fact]
    public void ADataFilesFolder_FoundByItsRowInTheIndex_IsRefusedToo_WhenOutlookDoesNotSayWhereItStands()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.FoldersHaveRows = true;
        Folder asked = inbox.Mailbox.Holding(world, "Projects/Orders", 3);
        world.PutIndexed(inbox, "invoice of another folder", Noon.AddDays(-2));
        using MailService service = world.Service();
        Assert.Empty(service.Search(Request(folderId: asked.Id)).Hits);

        asked.NamesGiven = Array.Empty<string>();
        Assert.Contains("where this folder stands", Refused(service, Request(folderId: asked.Id)).Message, StringComparison.Ordinal);
    }

    // ============================================================ a folder and a shared mailbox of one name

    [Fact]
    public void AFolderThatIsCalledLikeASharedMailbox_IsFound_InWhicheverMailboxItStands()
    {
        SearchWorld world = WithSales(out Mailbox sales);
        world.PutIndexed(sales["Inbox"], "invoice in the shared mailbox", Noon.AddDays(-2));
        Mailbox archive = world.DataFile("Archive");
        world.PutIndexed(archive.Holding(world, "Sales", 1), "invoice in the data file", Noon.AddDays(-3));
        world.PutIndexed(archive.Holding(world, "Sales/Orders", 1), "invoice one folder deeper", Noon.AddDays(-4));
        world.PutIndexed(sales.SharedUnder!.Holding(world, "Sales", 1), "invoice in the account", Noon.AddDays(-5));
        Mailbox bob = world.Account("bob@example.com", "AA11", "3c4d");
        world.PutIndexed(bob.Holding(world, "Sales/Orders", 1), "invoice in another account", Noon.AddDays(-6));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice in the data file", "invoice one folder deeper" }, Subjects(service.Search(Request(archive.Id))));
        Assert.Equal(new[] { "invoice in the account" }, Subjects(service.Search(Request(sales.SharedUnder.Id))));
        Assert.Equal(new[] { "invoice in another account" }, Subjects(service.Search(Request(bob.Id))));
        Assert.Equal(new[] { "invoice in the shared mailbox" }, Subjects(service.Search(Request(sales.Id))));
        Assert.Equal(5, service.Search(Request()).Hits.Count);
    }

    /// <summary>The numbers fit, and the refusal says what is wrong: nothing is to be told apart, the index does not have the mailbox.</summary>
    [Fact]
    public void AFolderOfADataFileThatIsCalledLikeASharedMailbox_IsNeverTakenForThatMailbox()
    {
        SearchWorld world = new();
        Mailbox account = world.Account(Alice, "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", account);
        world.Put(sales.Holding(world, "Inbox", 0), "invoice the index does not have", Noon.AddDays(-200));
        world.DataFile("Archive").Holding(world, "Sales/Inbox", 1);
        using MailService service = world.Service();

        Assert.Equal("sharedNotInTheIndex", Refused(service, Request(sales.Id)).Refusal.Reason);
        Assert.Equal("sharedNotInTheIndex", Refused(service, Request()).Refusal.Reason);
    }

    // ============================================================ two folders of one name in a shared mailbox

    [Fact]
    public void AFolderTheIndexFilesAsOneWithTheOneAskedFor_IsNamed_BecauseAHitCanBeOfEither()
    {
        SearchWorld world = WithSales(out Mailbox sales);
        Folder regions = sales.Holding(world, "Regions", 0);
        sales.Holding(world, "Regions/North", 0);
        sales.Holding(world, "Regions/South", 0);
        Folder north = sales.Holding(world, "Regions/North/Orders", 2), south = sales.Holding(world, "Regions/South/Orders", 2);
        world.PutIndexed(north, "invoice from the north", Noon.AddDays(-2));
        world.PutIndexed(south, "invoice from the south", Noon.AddDays(-3));
        AllIsHere(world, sales);
        using MailService service = world.Service();

        SearchOutcome one = service.Search(Alone(north));
        Assert.Equal(new[] { "invoice from the north", "invoice from the south" }, Subjects(one));
        Assert.True(one.Scope!.PathShared);
        Assert.Equal(
            "Windows Search does not tell folders of one name in 'Sales' apart, so a hit can also stand in 'Regions/South/Orders', which was not asked for. "
            + "read says in which folder a mail stands.",
            Assert.Single(one.Advice!));

        // Both were asked for: there is nothing to tell apart, and their one name is asked for once.
        SearchOutcome both = service.Search(Request(folderId: regions.Id));
        Assert.Equal(new[] { "invoice from the north", "invoice from the south" }, Subjects(both));
        Assert.Equal((null, null), (both.Scope!.PathShared, both.Advice));
        Assert.Equal(new[] { "Sales/Regions", "Sales/North", "Sales/South", "Sales/Orders" }, AskedOfTheIndex(world));
    }

    [Fact]
    public void AFolderWithoutMail_GivesNoneOfItsNamesakes()
    {
        SearchWorld world = WithSales(out Mailbox sales);
        Folder north = sales.Holding(world, "North/Orders", 0);
        world.PutIndexed(sales.Holding(world, "South/Orders", 2), "invoice from the south", Noon.AddDays(-3));
        AllIsHere(world, sales);
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request(folderId: north.Id));

        Assert.Empty(answer.Hits);
        Assert.Equal((null, null), (answer.Scope!.PathShared, answer.Advice));
    }

    // ============================================================ a name with a slash or a space in it

    [Fact]
    public void AFolderWhoseNameHoldsASlash_AndTwoFoldersBelowEachOther_AreToldApart_ThoughTheyHaveOnePath()
    {
        SearchWorld world = WithSales(out Mailbox sales);
        Folder archive = sales.Holding(world, "Archive", 0);
        Folder oneName = sales.Holding(world, "Archive/2024/25", 1, names: new[] { "Archive", "2024/25" });
        Folder year = sales.Holding(world, "Archive/2024", 1);
        Folder week = sales.Holding(world, "Archive/2024/25", 1);
        world.PutIndexed(oneName, "invoice of the season", Noon.AddDays(-2));
        world.PutIndexed(week, "invoice of the week", Noon.AddDays(-3));
        using MailService service = world.Service();

        void Finds(SearchRequest request, string[] subjects, string[] names)
        {
            Assert.Equal(subjects, Subjects(service.Search(request)));
            Assert.Equal(names.Select(n => "Sales/" + n), AskedOfTheIndex(world));
        }

        Finds(Alone(oneName), new[] { "invoice of the season" }, new[] { "2024/25" });
        Finds(Request(folderId: oneName.Id), new[] { "invoice of the season" }, new[] { "2024/25" });
        Finds(Alone(week), new[] { "invoice of the week" }, new[] { "25" });
        Finds(Request(folderId: year.Id), new[] { "invoice of the week" }, new[] { "2024", "25" });
        Finds(Request(folderId: archive.Id), new[] { "invoice of the season", "invoice of the week" }, new[] { "Archive", "2024/25", "2024", "25" });
    }

    [Theory]
    [InlineData("Sales", "Fun ")]
    [InlineData("Sales", "trail/")]
    [InlineData("Sales", " lead")]
    [InlineData("Sam 50% *?", "Q1*?")]
    public void ANameInASharedMailbox_IsAskedForAsOutlookHasIt_AndNotAsAnAddressWritesIt(string mailbox, string name)
    {
        SearchWorld world = WithSales(out Mailbox shared, mailbox);
        Folder folder = shared.Holding(world, "Inbox/" + name, 1, names: new[] { "Inbox", name });
        world.PutIndexed(folder, "invoice one", Noon.AddDays(-2));
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request(folderId: folder.Id))));
        Assert.Equal(new[] { mailbox + "/" + name }, AskedOfTheIndex(world));
    }

    // ============================================================ what was asked, and what the answer says of it

    /// <summary>Windows Search fails at about 100 paths in one query, so a longer list is not sent: the whole mailbox is asked then.</summary>
    [Theory]
    [InlineData(FolderScopeResolver.DelegateFolderOrSetCap, "delegate_folders")]
    [InlineData(FolderScopeResolver.DelegateFolderOrSetCap + 1, "delegate_store_widened")]
    public void HoweverManyFoldersWereAskedFor_TheFirstMailOfAnotherOneIsNoHit(int folders, string shape)
    {
        SearchWorld world = WithSales(out Mailbox sales);
        Folder top = sales.Holding(world, "Projects", 1);
        for (int i = 1; i < folders; i++)
        {
            sales.Holding(world, "Projects/Project " + i, 1);
        }

        world.PutIndexed(sales["Projects/Project 7"], "invoice of project 7", Noon.AddDays(-2));
        Folder apart = sales.Holding(world, "Private", 0);
        world.Before = (step, nth) =>
        {
            if (step == "search" && nth == 1)
            {
                // No count so far knows that the index has this folder.
                world.PutIndexed(apart, "invoice nobody asked for", Noon.AddDays(-1));
            }
        };
        using MailService service = world.Service();

        SearchOutcome answer = service.Search(Request(folderId: top.Id));

        Assert.Equal(new[] { "invoice of project 7" }, Subjects(answer));
        int asked = AskedOfTheIndex(world).Count;
        Assert.Equal(folders > FolderScopeResolver.DelegateFolderOrSetCap ? 0 : folders, asked);
        Assert.Equal((shape, asked == 0 ? null : asked), (answer.Scope!.Shape, answer.Scope.FolderNamesMatched));
    }

    [Fact]
    public void TheNumberOfFoldersInTheAnswer_IsOfTheQueryThatWasSent_AlsoAfterOneWasMade()
    {
        SearchWorld world = WithSales(out Mailbox sales);
        Folder archive = sales.Holding(world, "Archive", 1);
        sales.Holding(world, "Archive/2024", 1);
        using MailService service = world.Service();
        Assert.Equal((2, 2), (service.Search(Request(folderId: archive.Id)).Scope!.FolderNamesMatched, AskedOfTheIndex(world).Count));

        world.PutIndexed(sales.Holding(world, "Archive/2025", 1), "invoice one", Noon.AddDays(-2));

        SearchOutcome answer = service.Search(Request(folderId: archive.Id));
        Assert.Equal(new[] { "invoice one" }, Subjects(answer));
        Assert.Equal((3, 3), (answer.Scope!.FolderNamesMatched, AskedOfTheIndex(world).Count));
    }
}
