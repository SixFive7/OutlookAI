// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// create_folder, move_mail and archive_mail over the wire, on a real mail: it is found by a search, or by its EntryID where the
/// index does not hold the hub, moved into a test folder and archived from there. Everything stays in the hub, and the mail and
/// the folder are gone afterwards.
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class MoveArchiveLiveMcpToolTests
{
    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public MoveArchiveLiveMcpToolTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "Transport")]
    public async Task MoveAndArchive_GoldenShapes_OverRealStdio()
    {
        // A test folder of an earlier run would spoil what is asserted about the one that is made here.
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        string seedSubject = _fixture.TaggedSubject("t3 move seed");
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, "T3 D39 seed body " + Marker, null);
            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);

            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(8));

            string hitId = await client.IdOfArrivedMailAsync(_fixture.Settings, Marker, arrived);

            // --- create_folder, then move_mail into it by its ID.
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Folder, "create_folder");
            JsonElement madeFolder = await client.CallToolAsync("create_folder", new
            {
                parent_id = WireIds.RootFolderId(Hub),
                name = _fixture.TestFolderName,
            });
            Assert.True(madeFolder.GetProperty("created").GetBoolean());
            Assert.Equal(_fixture.TestFolderName, madeFolder.GetProperty("folder").GetString());
            Assert.Equal(WireIds.StoreId(Hub), madeFolder.GetProperty("storeId").GetString());
            string testFolderId = madeFolder.GetProperty("folderId").GetString()!;

            JsonElement move = await client.CallToolAsync("move_mail", new
            {
                ids = new[] { hitId },
                folder_id = testFolderId,
            });
            Assert.Equal(1, move.GetProperty("requested").GetInt32());
            Assert.Equal(1, move.GetProperty("moved").GetInt32());
            Assert.Equal(0, move.GetProperty("failed").GetInt32());
            Assert.Equal(_fixture.TestFolderName, move.GetProperty("targetFolder").GetString());
            Assert.Equal(testFolderId, move.GetProperty("targetFolderId").GetString());
            Assert.False(move.TryGetProperty("createdFolders", out _), "move_mail creates no folder since Q134 (i)");
            Assert.Contains("newEntryId", move.GetProperty("advice").EnumerateArray().Select(a => a.GetString()!).Single(),
                StringComparison.Ordinal);

            JsonElement movedItem = move.GetProperty("items").EnumerateArray().Single();
            Assert.Equal(hitId, movedItem.GetProperty("id").GetString());
            Assert.True(movedItem.GetProperty("ok").GetBoolean());
            Assert.Equal(Hub, movedItem.GetProperty("store").GetString(), ignoreCase: true);

            // There has to be a folder to put it back into. That putting it back works is held by T2/LiveMoveArchiveTests.
            string fromFolder = movedItem.GetProperty("fromFolder").GetString()!;
            Assert.False(string.IsNullOrEmpty(fromFolder));
            Assert.False(string.IsNullOrEmpty(movedItem.GetProperty("fromFolderId").GetString()));
            Assert.Equal(_fixture.TestFolderName, movedItem.GetProperty("toFolder").GetString());
            Assert.Equal(testFolderId, movedItem.GetProperty("toFolderId").GetString());
            string oldEntryId = movedItem.GetProperty("oldEntryId").GetString()!;
            string newEntryId = movedItem.GetProperty("newEntryId").GetString()!;
            Assert.True(newEntryId.Length >= 48);
            Assert.NotEqual(oldEntryId, newEntryId);
            _output.WriteLine("wire create_folder + move_mail ok: hit id flow, folder made by create_folder, moved by its ID, EntryID changed");

            // The hit id still works after the move, because the server keeps the new EntryID with it. Without an index there
            // is no hit, and the old EntryID names nothing any more.
            bool byHit = LiveSearches.IndexHoldsTheHub(_fixture.Settings);
            JsonElement read = await client.CallToolAsync("read", new { id = byHit ? hitId : newEntryId, max_body_chars = 200 });
            Assert.Equal(seedSubject, read.GetProperty("subject").GetString());
            Assert.Equal(newEntryId, read.GetProperty("entryId").GetString(), ignoreCase: true);
            _output.WriteLine(byHit ? "hit id survived the move (cache refreshed to newEntryId)" : "no index here: the moved mail was read by its new EntryID");

            // --- archive_mail, by EntryID. A hub in a data file, as on the test guests, has no Archive folder until
            // archive_mail makes one, and then the answer has to say so. So whether there is one is asked first, without
            // making it.
            ComArchiveFolderInfo? archiveBefore = _fixture.VerifySession.TryResolveArchiveFolder(Hub, out string? beforeError);
            Assert.True(
                archiveBefore != null || beforeError == ArchiveFolderResolution.NoDesignatedArchiveFolder,
                "hub archive lookup failed before archiving: " + beforeError);

            JsonElement archive = await client.CallToolAsync("archive_mail", new { ids = new[] { newEntryId } });
            Assert.Equal(1, archive.GetProperty("requested").GetInt32());
            Assert.Equal(1, archive.GetProperty("archived").GetInt32());
            Assert.Equal(0, archive.GetProperty("failed").GetInt32());

            JsonElement archiveFolder = archive.GetProperty("archiveFolders").EnumerateArray().Single();
            Assert.Equal(Hub, archiveFolder.GetProperty("store").GetString(), ignoreCase: true);
            Assert.False(string.IsNullOrEmpty(archiveFolder.GetProperty("folder").GetString()));
            Assert.Equal("outlookDefaultFolder", archiveFolder.GetProperty("via").GetString());
            if (archiveBefore == null)
            {
                string created = archive.GetProperty("createdFolders").EnumerateArray().Single().GetString()!;
                Assert.Equal(
                    MailService.CreatedArchiveFolderLabel(Hub, archiveFolder.GetProperty("folder").GetString()!),
                    created,
                    ignoreCase: true);
                _output.WriteLine($"wire archive_mail created and reported the hub's Archive folder: {created}");
            }
            else
            {
                Assert.False(archive.TryGetProperty("createdFolders", out _), "nothing was created, so nothing may be reported");
            }

            JsonElement archivedItem = archive.GetProperty("items").EnumerateArray().Single();
            Assert.True(archivedItem.GetProperty("ok").GetBoolean());
            Assert.Equal(_fixture.TestFolderName, archivedItem.GetProperty("fromFolder").GetString());
            Assert.Equal(archiveFolder.GetProperty("folder").GetString(), archivedItem.GetProperty("toFolder").GetString());
            Assert.NotEqual(newEntryId, archivedItem.GetProperty("newEntryId").GetString());
            _output.WriteLine($"wire archive_mail ok: landed in designated '{archiveFolder.GetProperty("folder").GetString()}'");

            Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
        }
        finally
        {
            // Folders first: what is in them goes to Deleted Items, and the removal of the items covers that.
            LiveOutlookTestMailer.DeleteTestFolders(Hub);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, Marker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        }

        // Outlook can show an item only after the removal above ended. So it is removed once more, by tag and this run's marker,
        // and what is still there then is the failure.
        _fixture.AssertNoTaggedArtifactOrLiveTestFolder(_output.WriteLine);
        _output.WriteLine("t3 move/archive: 0 marker artifacts, 0 test folders remain in hub");

        // And the whole mailbox against the count from before.
        _output.WriteLine(_fixture.VerifyHubReconciled());
    }
}
