// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a search finds the folder its folder_id names (Q132 (i)): a local mail file's folder by its own index row - the store's
/// root by the provider UID its items carry, the folder's row by the node id the ID carries - and by Outlook where the index
/// has no such row; and a folder_id and store_id that contradict each other refused before anything is searched.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class FolderIdSearchRouteTests
{
    [Theory]
    [InlineData(true, "index")]
    [InlineData(false, "outlook")]
    public void AFolderOfADataFile_IsFoundByItsOwnRow_OrByOutlook_AndItAloneIsSearched(bool hasARow, string foundVia)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.FoldersHaveRows = hasARow;
        Folder folder = inbox.Mailbox.Holding(world, "Projects/2026", 2);
        world.PutIndexed(folder, "invoice of the project", Noon.AddDays(-2));
        world.PutIndexed(inbox, "invoice elsewhere", Noon.AddDays(-2));
        using MailService service = world.Service();

        SearchOutcome outcome = service.Search(Request(folderId: folder.Id));

        Assert.Equal(new[] { "invoice of the project" }, Subjects(outcome));
        Assert.Equal((foundVia, "Projects/2026"), (outcome.Scope!.FolderFoundVia, outcome.Scope.Folder));
        Assert.Equal((inbox.Mailbox.Id, folder.Id), (outcome.Scope.StoreId, outcome.Scope.FolderId));
        Assert.Equal(inbox.Mailbox.IndexPrefix + "/0/Projects/2026", IndexRows.ScopeOf(Assert.Single(world.Searched)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFolder_WhileOutlookDoesNotAnswer_IsRefused_AndNothingIsGuessed(bool exchange)
    {
        // A folder of a data file used to be answered from the index alone. Without Outlook nobody can tell whether it is all.
        SearchWorld world = OneDataFile(out Folder inbox);
        world.FoldersHaveRows = true;
        world.OutlookIsGone = true;
        byte[] id = new byte[46];
        Array.Copy(TestFolders.Uid(inbox.Mailbox.Name), 0, id, 4, 16);
        id[20] = 1;
        id[43] = 9;
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, Request(folderId: exchange ? OutlookIds.FolderIdFromEntryId(id) : inbox.Id)).Refusal;

        Assert.Equal("outlookDoesNotAnswer", refusal.Reason);
        Assert.Empty(world.Steps);
    }

    [Fact]
    public void AnOutlookThatNamesItsMailboxesAndThenNotTheFolder_DoesNotAnswer_AndTheFolderIdIsNotAtFault()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.NoWordOnAFolder = new TimeoutException("Outlook did not answer within the time given.");
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, Request(folderId: inbox.Id)).Refusal;

        Assert.Equal("outlookDoesNotAnswer", refusal.Reason);
        Assert.Empty(world.Searched);
    }

    [Fact]
    public void AFolderIdAndAStoreIdOfAnotherStore_AreRefusedBeforeAnythingIsSearched()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        using MailService service = world.Service();

        ArgumentException refused = Assert.Throws<ArgumentException>(
            () => service.Search(Request(storeId: TestFolders.StoreId("someone-else@example.com"), folderId: inbox.Id)));

        Assert.Contains("another store", refused.Message, StringComparison.Ordinal);
        Assert.Empty(world.Steps);
    }
}
