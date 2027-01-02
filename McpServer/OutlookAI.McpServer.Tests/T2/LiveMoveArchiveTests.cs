// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// <c>move_mail</c> and <c>archive_mail</c> on a real mailbox. Everything is written in the test mailbox only: mails go
/// to a test folder and back by what the answer gives for an undo, and into the Archive folder; the calls that have to
/// be refused are refused and move nothing; each move has its audit line. In every other store the Archive folder is
/// only looked up. What a test makes, the folder included, is deleted by the tested helpers, and the test asserts that
/// nothing is left.
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveMoveArchiveTests
{
    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveMoveArchiveTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    [Fact]
    [Trait("Requires", "MultipleStores")]
    public void ArchiveResolution_AllFiveStores_ReadOnly()
    {
        List<string> stores = _fixture.Settings.ExpectedStoreDisplayNames
            .Concat(_fixture.Settings.ExpectedDelegateStoreDisplayNames)
            .ToList();
        Assert.True(stores.Count >= 2, "live settings must name the account stores");
        IReadOnlyList<ComStoreDetail> details = _fixture.VerifySession.GetStoreDetails();

        foreach (string store in stores)
        {
            ComStoreDetail? detail = details.FirstOrDefault(
                d => string.Equals(d.DisplayName, store, StringComparison.OrdinalIgnoreCase));
            Assert.True(detail != null, $"store '{store}' is not in the profile");
            bool exchange = SpecialFolders.IsExchangeStore(detail!.ExchangeStoreType);

            // The lookup must not make a folder. In a data file that lacks an Archive or a Junk Email folder, asking
            // Outlook for it creates it, in somebody's own mailbox. So the folder list is read from the top, which
            // makes nothing, before and after. Exchange stores are not compared: a delegate store's folders come in bit
            // by bit, so two readings of an unchanged store can differ, and Exchange always has these folders.
            IReadOnlyList<string>? foldersBefore = exchange ? null : FolderPathsOf(store);
            ComArchiveFolderInfo? archive = _fixture.VerifySession.TryResolveArchiveFolder(store, out string? error);
            if (foldersBefore != null)
            {
                AssertFolderListUnchanged(store, foldersBefore, FolderPathsOf(store));
            }

            if (archive == null)
            {
                // Only a data file may have no Archive folder, and only "none" is an answer. One that could not be read
                // is a failure of the lookup.
                Assert.False(exchange, $"store '{store}': archive resolution failed ({error})");
                Assert.True(
                    error == ArchiveFolderResolution.NoDesignatedArchiveFolder,
                    $"store '{store}': archive resolution failed ({error}) - expected either a designated folder "
                    + "or " + ArchiveFolderResolution.NoDesignatedArchiveFolder);
                _output.WriteLine($"store='{store}' has no designated Archive folder - reported, nothing created");
                continue;
            }

            if (exchange)
            {
                // On Exchange it is Outlook's own GetDefaultFolder(39).
                Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, archive.Via);
            }
            else
            {
                // Found by what the store itself records, without asking Outlook for the folder. In a data file that is
                // block 0x800F of the Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX, where Outlook writes down the Archive
                // folder it made.
                Assert.Contains(
                    archive.Via,
                    new[]
                    {
                        ArchiveFolderResolution.ViaInboxArchiveProperty,
                        ArchiveFolderResolution.ViaInboxPersistData,
                        ArchiveFolderResolution.ViaStoreArchiveProperty,
                        ArchiveFolderResolution.ViaRootArchiveProperty,
                    });
            }

            Assert.False(string.IsNullOrEmpty(archive.Name));
            Assert.False(string.IsNullOrEmpty(archive.StoreRelativePath));
            Assert.DoesNotContain('\\', archive.StoreRelativePath);
            Assert.True(archive.EntryId.Length >= 48, "folder EntryID expected");
            Assert.Equal(store, archive.StoreDisplayName);

            // The name of a well-known folder is no mail content. It shows that the folder is found in any language.
            _output.WriteLine($"store='{store}' archive='{archive.StoreRelativePath}' via={archive.Via}");
        }
    }

    /// <summary>
    /// A folder in one of <paramref name="stores"/> to which move_mail could move a mail: not a store's top, and not
    /// one that the move refuses (Deleted Items and what is in it, the Outbox, a folder for other things than mail). It
    /// is only read, through the test's own session (<see cref="OutlookComSession.TryDescribeFolder"/>). Fails when no
    /// store has one.
    /// </summary>
    private (string Store, string FolderId) AFolderAMoveCouldTarget(IEnumerable<string> stores)
    {
        foreach (string store in stores)
        {
            foreach (FolderView folder in LiveIds.Folders(Service, store))
            {
                if (folder.FolderId == null
                    || !OutlookAI.Core.Mapi.OutlookIds.TryDecodeFolderId(folder.FolderId, "folder", out string hex, out _))
                {
                    continue;
                }

                ComFolderDetail? detail = _fixture.VerifySession.TryDescribeFolder(hex, out _);
                if (detail != null && !detail.IsStoreRoot && detail.RefusedAsTarget == null)
                {
                    return (store, folder.FolderId);
                }
            }
        }

        throw new InvalidOperationException(
            "No store but the hub has a folder move_mail could target, so the cross-store refusal cannot be shown here.");
    }

    /// <summary>The paths of a store's folders, read from the top, which makes no folder.</summary>
    private IReadOnlyList<string> FolderPathsOf(string store)
    {
        ComFolderPathList paths = _fixture.VerifySession.ListFolderPaths(store, null, MailService.FolderWalkAbsoluteCap);
        Assert.False(paths.Incomplete, $"store '{store}': the folder walk was cut short, so an unchanged list would prove nothing");
        return paths.Segments.Select(FolderScopeResolver.JoinNames).OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>
    /// Fails with counts and the names of folders that appeared, and says nothing else about the store: a folder that
    /// appeared is one that the lookup made, never mail.
    /// </summary>
    private static void AssertFolderListUnchanged(string store, IReadOnlyList<string> before, IReadOnlyList<string> after)
    {
        List<string> appeared = after.Except(before, StringComparer.OrdinalIgnoreCase).ToList();
        int vanished = before.Except(after, StringComparer.OrdinalIgnoreCase).Count();
        Assert.True(
            appeared.Count == 0 && vanished == 0,
            $"store '{store}': the READ-ONLY archive lookup changed the folder list ({before.Count} -> {after.Count}); "
            + $"appeared: [{string.Join(", ", appeared)}], vanished: {vanished}");
    }

    [Fact]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void MoveChain_TestFolderRoundTrip_Archive_Guards_Audit_Cleanup()
    {
        // A run that broke off can have left a test folder, and the test needs to make it itself.
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        int auditLinesBefore = CountAuditLines();
        string seedSubject = _fixture.TaggedSubject("move seed");
        string? currentEntryId = null;
        try
        {
            // A mail from the test mailbox to itself. The EntryID is that of the copy in the Inbox.
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(
                Hub, seedSubject, "Move and archive seed body " + Marker, null);
            currentEntryId = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc).EntryId;
            _output.WriteLine("seed arrived in hub Inbox");
            string hubStoreId = LiveIds.StoreId(Service, Hub);

            // An agent looks for the folder by its name first: find_folder offers none yet, and asking makes none.
            FindFolderOutcome before = Service.FindFolder(_fixture.TestFolderName, hubStoreId);
            Assert.DoesNotContain(before.Candidates, c => string.Equals(c.Name, _fixture.TestFolderName, StringComparison.OrdinalIgnoreCase));

            // create_folder makes it at the top of the mailbox and gives its ID.
            CreateFolderOutcome made = LiveIds.CreateTestFolder(
                Service, Hub, LiveIds.RootFolderId(Service, Hub), _fixture.TestFolderName);
            Assert.True(made.Created);
            Assert.Equal(_fixture.TestFolderName, made.Name);
            Assert.Equal(_fixture.TestFolderName, made.Folder);
            Assert.Equal(hubStoreId, made.StoreId);
            string testFolderId = made.FolderId;
            FindFolderOutcome after = Service.FindFolder(_fixture.TestFolderName, hubStoreId);
            Assert.Equal(testFolderId, Assert.Single(after.Candidates, c => c.Match == "exact").FolderId);
            OperationOutcomeException secondCreate = Assert.Throws<OperationOutcomeException>(
                () => LiveIds.CreateTestFolder(Service, Hub, LiveIds.RootFolderId(Service, Hub), _fixture.TestFolderName));
            Assert.Equal(MutationOutcome.Unchanged, secondCreate.Outcome);
            Assert.Contains(testFolderId, secondCreate.Message, StringComparison.Ordinal);
            _output.WriteLine("create_folder made the test folder, find_folder found it by name, a second create was refused naming it");

            // Inbox to test folder, by its ID.
            MoveMailOutcome move1 = Service.MoveMail(new[] { currentEntryId }, testFolderId);
            Assert.Equal(1, move1.Moved);
            MoveItemView item1 = Assert.Single(move1.Items);
            Assert.True(item1.Ok, item1.Error);
            Assert.Equal(Hub, item1.Store, ignoreCase: true);
            Assert.Equal(hubStoreId, item1.StoreId);
            Assert.Equal("Inbox", item1.FromFolder);
            Assert.Equal(LiveIds.FolderId(Service, Hub, "Inbox"), item1.FromFolderId);
            Assert.Equal(_fixture.TestFolderName, item1.ToFolder);
            Assert.Equal(testFolderId, item1.ToFolderId);
            Assert.Equal(testFolderId, move1.TargetFolderId);
            Assert.Equal(currentEntryId, item1.OldEntryId, ignoreCase: true);
        Assert.NotEqual(item1.OldEntryId, item1.NewEntryId, StringComparer.OrdinalIgnoreCase); // Outlook gives every moved item a new EntryID
            Assert.NotNull(move1.Advice);
            Assert.Contains(MailService.MoveEntryIdAdvice, move1.Advice!);

            // The new ID opens the mail that was sent.
            ComOpenResult? reopened = _fixture.VerifySession.TryOpenItem(item1.NewEntryId!, _fixture.GetStoreId(Hub), out string? openError);
            Assert.True(reopened != null, $"moved item must open by newEntryId ({openError})");
            Assert.Equal(seedSubject, reopened!.Subject);

            // The old ID may open it for a while still on a cached Exchange mailbox, so that is only printed. What
            // counts is that the new ID is the mail's and that the two differ.
            ComOpenResult? staleOpen = _fixture.VerifySession.TryOpenItem(item1.OldEntryId!, _fixture.GetStoreId(Hub), out string? staleError);
            _output.WriteLine($"move 1 ok: Inbox -> test folder, EntryID changed; old id open -> {(staleOpen == null ? "stale (" + staleError + ")" : "still mapped")}");

            // The undo: back to the Inbox by nothing but what the answer gave.
            MoveMailOutcome move2 = Service.MoveMail(new[] { item1.NewEntryId! }, item1.FromFolderId!);
            MoveItemView item2 = Assert.Single(move2.Items);
            Assert.True(item2.Ok, item2.Error);
            Assert.Equal(_fixture.TestFolderName, item2.FromFolder);
            Assert.Equal(testFolderId, item2.FromFolderId);
            Assert.Equal("Inbox", item2.ToFolder);
            Assert.NotEqual(item2.OldEntryId, item2.NewEntryId, StringComparer.OrdinalIgnoreCase);
            currentEntryId = item2.NewEntryId!;
            _output.WriteLine("move 2 ok: undo via fromFolderId landed back in Inbox");

            // A target folder in another store is refused for each mail, and the mail stays where it is. The other
            // store is only read. It has to be a folder that a move could go to, because a refused target refuses the
            // whole call before any mail is looked at. A data file need not have an Inbox. On the Exchange VM the other
            // mailbox is a real one, and the guard of the live tests refuses the move before the product sees it.
            (string otherStore, string otherFolderId) = AFolderAMoveCouldTarget(
                _fixture.Settings.ExpectedStoreDisplayNames.Where(s => !string.Equals(s, Hub, StringComparison.OrdinalIgnoreCase)));
            _output.WriteLine("cross-store target: a folder of '" + otherStore + "'");
            MoveMailOutcome cross = Service.MoveMail(new[] { currentEntryId }, otherFolderId);
            Assert.False(cross.Items[0].Ok);
            Assert.Contains(
                LiveRunItemCheck.Current == null ? "only within its own store" : LiveRunItemCheck.Refused, cross.Items[0].Error, StringComparison.Ordinal);
            Assert.NotNull(_fixture.VerifySession.TryOpenItem(currentEntryId, _fixture.GetStoreId(Hub), out _));

            // Deleted Items is refused as a target, so that a move cannot become a delete. The folder is checked before
            // any mail, and the whole call is refused with nothing moved.
            OperationOutcomeException trash = Assert.Throws<OperationOutcomeException>(
                () => Service.MoveMail(new[] { currentEntryId }, LiveIds.FolderId(Service, Hub, "Deleted Items")));
            Assert.Equal(MutationOutcome.Unchanged, trash.Outcome);
            Assert.Contains("cannot delete mail", trash.Message, StringComparison.Ordinal);
            Assert.NotNull(_fixture.VerifySession.TryOpenItem(currentEntryId, _fixture.GetStoreId(Hub), out _));

            // Archive: the mail goes to the mailbox's own Archive folder. A data file has none until archive_mail makes
            // it, and then the answer must name it under createdFolders; a mailbox that has one reports nothing made.
            // This lookup makes none, so the question does not change its own answer.
            ComArchiveFolderInfo? archiveBefore = _fixture.VerifySession.TryResolveArchiveFolder(Hub, out string? beforeError);
            Assert.True(
                archiveBefore != null || beforeError == ArchiveFolderResolution.NoDesignatedArchiveFolder,
                "hub archive lookup failed before archiving: " + beforeError);
            ArchiveMailOutcome archived = Service.ArchiveMail(new[] { currentEntryId });
            MoveItemView archivedItem = Assert.Single(archived.Items);
            Assert.True(archivedItem.Ok, archivedItem.Error);
            Assert.Equal(1, archived.Archived);

            // Looked up after the move, apart from the answer: the folder that archive_mail used or made.
            ComArchiveFolderInfo hubArchive = _fixture.VerifySession.TryResolveArchiveFolder(Hub, out string? resolveError)
                ?? throw new InvalidOperationException("hub archive resolution failed after archiving: " + resolveError);
            if (archiveBefore == null)
            {
                string created = Assert.Single(archived.CreatedFolders!);
                Assert.Equal(MailService.CreatedArchiveFolderLabel(Hub, hubArchive.StoreRelativePath), created, ignoreCase: true);
                _output.WriteLine($"archive_mail created and reported the hub's Archive folder: {created}");
            }
            else
            {
                Assert.Null(archived.CreatedFolders);
                Assert.Equal(archiveBefore.EntryId, hubArchive.EntryId, ignoreCase: true);
            }

            Assert.Equal("Inbox", archivedItem.FromFolder);
            Assert.Equal(hubArchive.StoreRelativePath, archivedItem.ToFolder);
            ArchiveFolderView hubView = Assert.Single(archived.ArchiveFolders!);
            Assert.Equal(Hub, hubView.Store, ignoreCase: true);
            Assert.Equal(hubStoreId, hubView.StoreId);
            Assert.Equal(hubArchive.StoreRelativePath, hubView.Folder);
            Assert.Equal(OutlookAI.Core.Mapi.OutlookIds.FolderIdFromEntryId(hubArchive.EntryId), hubView.FolderId);
            Assert.Equal(hubView.FolderId, archivedItem.ToFolderId);

            // archive_mail itself finds the folder through Outlook, on every kind of store.
            Assert.Equal(ArchiveFolderResolution.ViaOutlookDefaultFolder, hubView.Via);

            // The mail is in that folder, read apart from the answer.
            ComDraftInfo? inArchive = _fixture.VerifySession.TryGetMailInfo(
                archivedItem.NewEntryId!, _fixture.GetStoreId(Hub), out string? infoError);
            Assert.True(inArchive != null, $"archived item must open ({infoError})");
            Assert.Equal(hubArchive.EntryId, inArchive!.ParentFolderEntryId, ignoreCase: true);
            currentEntryId = archivedItem.NewEntryId!;
            _output.WriteLine($"archive ok: landed in designated '{hubArchive.StoreRelativePath}' (via {hubArchive.Via})");

            // A mail that is in the Archive folder already is refused.
            ArchiveMailOutcome again = Service.ArchiveMail(new[] { currentEntryId });
            Assert.Equal(0, again.Archived);
            Assert.Contains("already in the target folder", again.Items[0].Error, StringComparison.Ordinal);

            // One audit line for each move, with both folders.
            IReadOnlyList<string> auditLines = ReadAuditLinesAfter(auditLinesBefore);
            AssertMoveAuditLine(auditLines, "move_mail", item1.OldEntryId!, item1.NewEntryId!, "Inbox", _fixture.TestFolderName);
            AssertMoveAuditLine(auditLines, "move_mail", item2.OldEntryId!, item2.NewEntryId!, _fixture.TestFolderName, "Inbox");
            AssertMoveAuditLine(auditLines, "archive_mail", archivedItem.OldEntryId!, archivedItem.NewEntryId!, "Inbox", hubArchive.StoreRelativePath);
            Assert.Equal(2, auditLines.Count(l => l.Contains(" op=move_mail ", StringComparison.Ordinal)));
            Assert.Equal(1, auditLines.Count(l => l.Contains(" op=archive_mail ", StringComparison.Ordinal)));
            _output.WriteLine("audit: 2 move_mail + 1 archive_mail lines with exact from->to");
        }
        finally
        {
            // Folders first: what is in them goes to Deleted Items, which the sweep covers with the Archive folder.
            // Only through these helpers, which delete by EntryID, tag and marker, and never by a pattern on a subject:
            // a pattern can match real mail.
            if (currentEntryId != null)
            {
                try
                {
                    LiveOutlookTestMailer.DeleteItemByEntryId(Hub, currentEntryId, Marker);
                }
                catch (Exception)
                {
                    // The sweep below decides.
                }
            }

            int foldersDeleted = LiveOutlookTestMailer.DeleteTestFolders(Hub);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                Hub, Marker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
            _output.WriteLine($"cleanup: foldersDeleted={foldersDeleted}");
        }

        // Nothing of the run is left in any folder of the sweep, the Archive folder included, and no test folder in the
        // mailbox.
        _fixture.AssertNoTaggedArtifactOrLiveTestFolder(_output.WriteLine);
        _output.WriteLine("post-suite: 0 tagged artifacts (incl. Archive), 0 test folders");

        // And every folder of the mailbox holds what it held before.
        _output.WriteLine(_fixture.VerifyHubReconciled());
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void AReportThatWasMovedAway_IsNeverTakenForTheOneThatCameWholeHoursEarlier()
    {
        // As many hours as this machine's clock is from UTC. Without the check, the earlier mail would be moved,
        // archived or read in place of the one that left the folder.
        LiveOutlookTestMailer.DeleteTestFolders(Hub);
        string subject = _fixture.TaggedSubject("hourly report");
        var mails = new List<string?>();
        try
        {
            ComMailBrief earlier = LiveInboxArrival.WaitFor(
                _fixture.VerifySession, Hub, subject, LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The report " + Marker, null));
            mails.Add(earlier.EntryId);
            ComMailBrief later = LiveInboxArrival.WaitFor(
                _fixture.VerifySession, Hub, subject, LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The report " + Marker, null),
                otherThan: earlier.EntryId);
            mails.Add(later.EntryId);
            double hours = Math.Max(1, Math.Abs(TimeZoneInfo.Local.GetUtcOffset(later.ReceivedTime!.Value).TotalHours));
            DateTime earlierUtc = later.ReceivedTime.Value.AddHours(-hours);
            LiveOutlookTestMailer.SetTimeReceived(Hub, earlier.EntryId, Marker, earlierUtc);

            IReadOnlyList<HitSummary> hits = BothFromTheIndex(subject, earlierUtc, later.ReceivedTime.Value);
            HitSummary ofLater = hits.Single(h => SameMail.AtOneTime(h.ReceivedUtc, later.ReceivedTime));
            HitSummary ofEarlier = hits.Single(h => SameMail.AtOneTime(h.ReceivedUtc, earlierUtc));

            // The user files the later one. The server that searched does not know of it.
            CreateFolderOutcome filed = LiveIds.CreateTestFolder(Service, Hub, LiveIds.RootFolderId(Service, Hub), _fixture.TestFolderName);
            using (OutlookAI.Core.Services.MailService another = LiveMailServices.CreateDefault())
            {
                MoveItemView gone = Assert.Single(another.MoveMail(new[] { later.EntryId }, filed.FolderId).Items);
                Assert.True(gone.Ok, gone.Error);
                mails.Add(gone.NewEntryId);
            }

            foreach (Func<object> tool in new Func<object>[]
                { () => Service.Read(ofLater.Id), () => Service.MoveMail(new[] { ofLater.Id }, filed.FolderId), () => Service.ArchiveMail(new[] { ofLater.Id }) })
            {
                string? said = null;
                try
                {
                    said = (tool() switch
                    {
                        MoveMailOutcome moved => moved.Items,
                        ArchiveMailOutcome archived => archived.Items,
                        _ => null,
                    })?.Single().Error;
                }
                catch (InvalidOperationException refused)
                {
                    said = refused.Message;
                }

                Assert.Contains("moved or deleted", said ?? "it took a mail", StringComparison.Ordinal);
                _output.WriteLine("refused: " + said);
            }

            ReadOutcome read = Service.Read(ofEarlier.Id);
            Assert.Equal(earlier.EntryId, read.EntryId, ignoreCase: true);
            Assert.Equal("Inbox", read.Folder);
            _output.WriteLine($"the earlier one, {hours} hours before it, is still in the Inbox and opens by its own hit ({read.LocatedVia})");
        }
        finally
        {
            _fixture.CleanUpHub(mails);
        }

        _fixture.AssertHubClean(_output.WriteLine);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AMoveThatOutlookRefuses_SaysThatNothingWasMoved_AndTheSameCallMovesTheMailLater()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);
        List<string?> mails = new();
        try
        {
            string held = LiveIds.EnsureTestFolder(Service, Hub, _fixture.TestFolderName);
            string target = LiveIds.EnsureTestFolder(Service, Hub, _fixture.TestFolderName + "/" + _fixture.TestFolderName + "-target");
            string[] ids = new[] { "stays", "goes" }.Select(label => Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: _fixture.TaggedSubject("refused move " + label),
                body: "A move that Outlook refuses.", display: false).EntryId).ToArray();
            mails.AddRange(ids);
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Move, "move_mail");
            string stays = Moved(Service.MoveMail(ids[..1], held).Items.Single());

            Assert.True(OutlookAI.Core.Mapi.OutlookIds.TryDecodeFolderId(held, "folder", out string heldHex, out string? notAnId), notAnId);
            using (MovesRefused refused = new(heldHex, _fixture.GetStoreId(Hub)))
            {
                IReadOnlyList<MoveItemView> batch = Service.MoveMail(new[] { stays, ids[1] }, target).Items;
                NotMoved(batch[0], 1);
                _ = Moved(batch[1]);
                NotMoved(Service.ArchiveMail(new[] { stays }).Items.Single(), 2);

                void NotMoved(MoveItemView item, int times)
                {
                    _output.WriteLine("refused by Outlook " + refused.Times + " time(s): " + (item.Error ?? "moved to '" + item.ToFolder + "', new id " + !string.Equals(item.NewEntryId, stays, StringComparison.OrdinalIgnoreCase)));
                    Assert.Equal((false, MutationOutcome.Unchanged, times), (item.Ok, item.Outcome, refused.Times));
                    Assert.Contains("Nothing was moved: the mail is still in its folder, with the same EntryID.", item.Error, StringComparison.Ordinal);
                    Assert.Equal(held, Service.Read(stays, maxBodyChars: 0).FolderId);
                }
            }

            MoveItemView again = Service.MoveMail(new[] { stays }, target).Items.Single();
            _ = Moved(again);
            Assert.Equal(target, again.ToFolderId);

            string Moved(MoveItemView item)
            {
                Assert.True(item.Ok, item.Error);
                mails.Add(item.NewEntryId);
                return item.NewEntryId!;
            }
        }
        finally
        {
            _fixture.CleanUpHub(mails);
        }

        _fixture.AssertHubClean(_output.WriteLine);
    }

    /// <summary>The hits of the two reports in the Inbox, once the index has both with the time they have now.</summary>
    private IReadOnlyList<HitSummary> BothFromTheIndex(string subject, DateTime oneUtc, DateTime otherUtc)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(TimeSpan.FromMinutes(5));
        while (true)
        {
            List<HitSummary> hits = Service.SearchWhenReady(new SearchRequest { Query = Marker, StoreId = LiveIds.StoreId(Service, Hub), Top = 50 }).Hits
                .Where(h => h.Source == "index" && h.Folder == "Inbox" && h.Subject == subject).ToList();
            if (hits.Count == 2 && new[] { oneUtc, otherUtc }.All(utc => hits.Any(h => SameMail.AtOneTime(h.ReceivedUtc, utc))))
            {
                return hits;
            }

            Assert.True(budget.HasTimeLeft, "the index did not have both reports with their times in 5 minutes: " + hits.Count + " of them, received "
                + string.Join(" and ", hits.Select(h => h.ReceivedUtc?.ToString("O", CultureInfo.InvariantCulture))));
            Thread.Sleep(TimeSpan.FromSeconds(5));
        }
    }

    // This process's own log: the service runs in the test process, and AuditIsolation points its log at a folder of
    // this test run, away from the machine's real one.
    private static int CountAuditLines() => AuditLines.Count(AuditLog.EffectiveLogPath);

    private static IReadOnlyList<string> ReadAuditLinesAfter(int skipCount) => AuditLines.After(AuditLog.EffectiveLogPath, skipCount);

    private static void AssertMoveAuditLine(
        IReadOnlyList<string> lines, string operation, string oldEntryId, string newEntryId, string fromFolder, string toFolder)
    {
        Assert.Contains(lines, l =>
            l.Contains(" op=" + operation + " ", StringComparison.Ordinal)
            && l.Contains("entryId=\"" + oldEntryId + "\"", StringComparison.OrdinalIgnoreCase)
            && l.Contains("newEntryId=\"" + newEntryId + "\"", StringComparison.OrdinalIgnoreCase)
            && l.Contains("fromFolder=\"" + fromFolder + "\"", StringComparison.Ordinal)
            && l.Contains("toFolder=\"" + toFolder + "\"", StringComparison.Ordinal));
    }
}
