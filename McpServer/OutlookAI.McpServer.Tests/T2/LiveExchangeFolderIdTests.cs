// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Folders addressed by ID on a real Exchange mailbox, read-only, on a cached Exchange account. Every folder of the test
/// account has a 66-character folder ID of kind X that reads back to an Exchange entry id; find_folder finds the Inbox by
/// its name under the same ID; a search scoped to that ID answers; and an Exchange-shaped ID that no folder has is
/// refused, never answered as an empty folder.
/// <para>
/// Nothing is created, moved or written. create_folder's refusals, and the refusal while Outlook does not answer, are
/// T1's: reaching either here would take a write tool or a stopped Outlook.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveExchangeFolderIdTests
{
    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveExchangeFolderIdTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryFolderOfTheTestAccount_HasA66CharacterKindXId_ThatReadsBackToAnExchangeEntryId()
    {
        IReadOnlyList<FolderView> folders = LiveIds.Folders(Service, Hub);
        Assert.NotEmpty(folders);
        foreach (FolderView folder in folders)
        {
            string id = folder.FolderId ?? throw new InvalidOperationException("list_folders shows no folderId for '" + folder.Path + "'.");
            Assert.True(id.Length == 66 && id[0] == 'X', "'" + folder.Path + "' has the folder ID '" + id + "', not 66 characters of kind X.");
            Assert.True(OutlookIds.TryDecodeFolderId(id, "folder_id", out string entryIdHex, out string? problem), problem);
            Assert.True(entryIdHex.Length == 92, "'" + folder.Path + "' reads back to " + (entryIdHex.Length / 2) + " bytes, not an Exchange folder's 46.");
        }

        _output.WriteLine("list_folders: " + folders.Count + " folders of the test account, every ID 66 characters of kind X, each reading back to a 46-byte entry id");
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void EveryStoreOfTheProfile_HasThe28CharacterStoreId_AnExchangeStoreOutlookDoesNotCacheToo()
    {
        // Every store's top folder is read, so every store has S and the provider UID, 28 characters, as its ID; the
        // online entry Exchange adds by itself (automapping) has one too. That entry is the test account's mailbox seen
        // twice, so its ID is the account's own, and the mailbox is listed and resolved once, through the cached entry.
        IReadOnlyList<StoreView> stores = Service.ListAccounts().Stores;
        Assert.NotEmpty(stores);
        foreach (StoreView store in stores)
        {
            string id = store.StoreId ?? throw new InvalidOperationException("list_accounts shows no storeId for a store.");
            Assert.True(id.Length == 28 && id[0] == 'S', "a store has the ID '" + id + "', not 28 characters of kind S.");
        }

        string hubId = LiveIds.StoreId(Service, Hub);
        int sharing = stores.Count(s => s.StoreId == hubId);
        Assert.Single(Service.ListFolders(hubId).Stores);
        _output.WriteLine("list_accounts: " + stores.Count + " store(s), every ID 28 characters of kind S; the test account's ID is shown by "
            + sharing + " of them, and list_folders for it walks one store");
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void FindFolder_FindsTheInboxByItsName_UnderTheIdListFoldersGives()
    {
        string listed = LiveIds.FolderId(Service, Hub, "Inbox");
        string found = LiveIds.FolderIdByName(Service, Hub, "Inbox");
        Assert.Equal(listed, found);
        _output.WriteLine("find_folder: the test account's Inbox by name, the same 66-character ID list_folders gives");
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void ASearchScopedToAnExchangeFolderId_Answers_AndAnIdNoFolderHasIsRefused()
    {
        string inbox = LiveIds.FolderId(Service, Hub, "Inbox");
        SearchOutcome scoped = Service.SearchWhenReady(new SearchRequest
        {
            Query = "oaiexchangefolderprobe",
            FolderId = inbox,
            Top = 5,
            SnippetChars = 0,
        });
        Assert.Empty(scoped.Hits);
        Assert.Equal(inbox, scoped.Scope?.FolderId);
        Assert.Equal("Inbox", scoped.Scope!.Folder);

        ArgumentException unknown = Assert.Throws<ArgumentException>(() => Service.Search(new SearchRequest
        {
            Query = "oaiexchangefolderprobe",
            FolderId = LiveIds.UnknownFolderIdIn(Service, Hub),
            Top = 5,
            SnippetChars = 0,
        }));
        Assert.Contains("No folder in this Outlook profile has the ID", unknown.Message, StringComparison.Ordinal);
        _output.WriteLine("search: scoped to the Inbox's Exchange folder ID it answered, with no hit for a term nothing carries; "
            + "an Exchange-shaped ID no folder has was refused");
    }
}
