// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The pure halves of folders and stores addressed by ID (Q131-Q136): the index scope a folder's own
/// row gives (Q132 (i)), find_folder's candidates (Q136 (ii)), create_folder's rules and refusals
/// (Q134 (i)), the store an ID names, and the refusal of every argument this release retired
/// (Q135 (i)). Every id here is synthetic.
/// </summary>
public sealed class FolderIdToolTests
{
    private const string Prefix = "mapi16://{S-1-5-21-1}/tier@vm.invalid($1234abcd)";

    // ------------------------------------------------------------------ the scope from a folder's own index row

    [Fact]
    public void AFolderRow_IsTheRecursiveScope_AndItsNamesAreDecoded()
    {
        FolderScopeResolution scope = FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Projects/50%25 off", includeSubfolders: true);

        Assert.Equal(FolderScopeKind.PrimaryRecursive, scope.Kind);
        Assert.Equal(Prefix + "/0/Projects/50%25 off", scope.Scope);
        Assert.Equal("Projects/50% off", scope.RequestedFolder);
        Assert.Equal(Prefix, scope.StoreScope);
    }

    [Fact]
    public void AFolderRow_NarrowedToTheFolderAlone_UsesItsDisplayPath()
    {
        FolderScopeResolution scope = FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Projects/a%2Fb", includeSubfolders: false);

        Assert.Equal(FolderScopeKind.PrimaryNonRecursive, scope.Kind);
        Assert.Equal(Prefix + "/0/Projects/a%2Fb", scope.Scope);
        Assert.Equal("/tier@vm.invalid/Projects/a/b", Assert.Single(scope.FolderPaths!));
    }

    [Fact]
    public void AFolderWhoseNameEndsWithASpace_KeepsItsSeparator_OrIsBoundByItsParent()
    {
        FolderScopeResolution recursive = FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Inbox/Fun ", includeSubfolders: true);
        Assert.Equal(Prefix + "/0/Inbox/Fun /", recursive.Scope);

        FolderScopeResolution only = FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Inbox/Fun ", includeSubfolders: false);
        Assert.Equal(Prefix + "/0/Inbox", only.Scope);
        Assert.Equal("/tier@vm.invalid/Inbox/Fun ", Assert.Single(only.FolderPaths!));
    }

    [Fact]
    public void AFolderRowWithAnEdgeName_GivesItsNamesWhole_AndANestedTrailingSpaceKeepsItsParentsSeparator()
    {
        // The edge names of the Q99 follow-up's review (runbook section 8 item 30), through the route a
        // mail file's folder ID is searched by first: its own index row. A '/' at either end of a name is
        // %2F in the URL, never a separator; a trailing-space folder inside a trailing-space folder is bound
        // by its parent's URL WITH the separator (re-review N4), the shape the index was measured to match.
        Assert.Equal("Edge//lead", FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/%2Flead", true).RequestedFolder);
        Assert.Equal("Edge/trail/", FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/trail%2F", true).RequestedFolder);
        Assert.Equal(
            "/tier@vm.invalid/Edge/trail/",
            Assert.Single(FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/trail%2F", false).FolderPaths!));
        Assert.Equal("Edge/a//b", FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/a%2F%2Fb", true).RequestedFolder);

        FolderScopeResolution nested = FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/outer /inner ", includeSubfolders: false);
        Assert.Equal(Prefix + "/0/Edge/outer /", nested.Scope);
        Assert.Equal("/tier@vm.invalid/Edge/outer /inner ", Assert.Single(nested.FolderPaths!));
        Assert.Equal(
            Prefix + "/0/Edge/outer /inner /",
            FolderScopeResolver.ForIndexedFolder(Prefix, Prefix + "/0/Edge/outer /inner ", includeSubfolders: true).Scope);
    }

    [Fact]
    public void ARowOfAnotherStore_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => FolderScopeResolver.ForIndexedFolder(
            Prefix, "mapi16://{S-1-5-21-1}/other($1)/0/Inbox", includeSubfolders: true));
        Assert.Throws<ArgumentException>(() => FolderScopeResolver.ForIndexedFolder(Prefix, Prefix, includeSubfolders: true));
    }

    [Fact]
    public void FolderNamesFromOutlook_AreEncodedOneNameAtATime_SoASlashStaysInItsName()
    {
        FolderScopeResolution scope = FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Projects", "Q3/Q4" }, includeSubfolders: true);

        Assert.Equal(Prefix + "/0/Projects/Q3%2FQ4", scope.Scope);
        Assert.Equal("Projects/Q3/Q4", scope.RequestedFolder);
        Assert.Equal(FolderScopeKind.WholeStore, FolderScopeResolver.ForPrimaryStoreSegments(Prefix, null, true).Kind);
    }

    [Fact]
    public void AFolderNameEndingWithASpace_KeepsItsSpace_InTheIndexScopeAndInTheFolderEquality()
    {
        // Salvaged with its fix from the Q99 follow-up (runbook section 8 item 30, measured on guest one):
        // the index keeps a trailing space in the URL and in System.ItemFolderPathDisplay, and a SCOPE ending
        // with it matches no row. So the space is kept everywhere, the recursive scope keeps its separator,
        // and the non-recursive one is the PARENT narrowed by the folder's exact display path.
        IReadOnlyList<string> folder = new[] { "Edge", "trail space " };
        FolderScopeResolution own = FolderScopeResolver.ForPrimaryStoreSegments(Prefix, folder, includeSubfolders: false);
        FolderScopeResolution deep = FolderScopeResolver.ForPrimaryStoreSegments(Prefix, folder, includeSubfolders: true);

        Assert.Equal(new[] { "/tier@vm.invalid/Edge/trail space " }, own.FolderPaths!);
        Assert.Equal(Prefix + "/0/Edge", own.Scope);
        Assert.Equal(Prefix + "/0/Edge/trail space /", deep.Scope);
        Assert.Equal(Prefix, FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "top " }, includeSubfolders: false).Scope);

        // The statements through the builder's own validators, in the one statement that carries the scope
        // and the folder paths and nothing else - no dates, so no reading of the machine's zone (Q144).
        string ownSql = WsSqlBuilder.BuildFolderScopeExistenceProbe(own.Scope, own.FolderPaths);
        string deepSql = WsSqlBuilder.BuildFolderScopeExistenceProbe(deep.Scope, null);
        Assert.Contains("System.ItemFolderPathDisplay='/tier@vm.invalid/Edge/trail space '", ownSql, StringComparison.Ordinal);
        Assert.Contains("SCOPE='" + Prefix + "/0/Edge'", ownSql, StringComparison.Ordinal);
        Assert.Contains("SCOPE='" + Prefix + "/0/Edge/trail space /'", deepSql, StringComparison.Ordinal);

        // A parent whose own name ends with a space is scoped WITH the separator too.
        FolderScopeResolution nestedOwn = FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Archive ", "2026 " }, false);
        Assert.Equal(Prefix + "/0/Archive /", nestedOwn.Scope);
        Assert.Equal(new[] { "/tier@vm.invalid/Archive /2026 " }, nestedOwn.FolderPaths!);
        Assert.Equal(Prefix + "/0/Archive /2026 /", FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Archive ", "2026 " }, true).Scope);
        Assert.Equal(Prefix + "/0/Archive /2026", FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Archive ", "2026" }, false).Scope);

        // Every other name keeps its own folder URL as the scope, byte for byte.
        Assert.Equal(Prefix + "/0/Edge/plain", FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Edge", "plain" }, false).Scope);
        Assert.Equal(Prefix + "/0/Edge/plain", FolderScopeResolver.ForPrimaryStoreSegments(Prefix, new[] { "Edge", "plain" }, true).Scope);

        // A trailing '/' is still a separator, and still dropped: a '/' inside a name is %2F.
        Assert.True(MapiItemUrl.TryBuildFolderPathDisplay(Prefix + "/0/Edge/trail space /", out string? display));
        Assert.Equal("/tier@vm.invalid/Edge/trail space ", display);
    }

    // ------------------------------------------------------------------ find_folder

    private static ComFolderTree Tree(params (string Store, string Path)[] folders)
    {
        return new ComFolderTree(
            folders.Select(f => new ComFolderInfo(
                f.Store, f.Path, f.Path.Split('/')[^1], 3, 1, TestFolders.FolderEntryId(f.Store, f.Path))).ToList(),
            stores: folders.Select(f => f.Store).Distinct()
                .Select(s => new ComStoreRoot(s, "store-" + s, TestFolders.RootEntryId(s))).ToList());
    }

    [Fact]
    public void FindFolder_OffersExactThenPathThenPartialMatches_EachWithItsIdAndStore()
    {
        ComFolderTree tree = Tree(
            ("Work", "Projects"),
            ("Work", "Projects/2026"),
            ("Work", "Archive/Projects old"),
            ("Home", "projects"));

        FindFolderOutcome found = MailService.MatchFolders(tree, "Projects", null);

        Assert.Equal("Projects", found.Name);
        Assert.Equal(new[] { "exact", "exact", "partial" }, found.Candidates.Select(c => c.Match).ToArray());
        Assert.Equal(new[] { "Projects", "projects", "Archive/Projects old" }, found.Candidates.Select(c => c.Folder).ToArray());
        FolderCandidateView first = found.Candidates[0];
        Assert.Equal(TestFolders.FolderId("Work", "Projects"), first.FolderId);
        Assert.Equal(TestFolders.StoreId("Work"), first.StoreId);
        Assert.Equal("Work", first.Store);
        Assert.Equal(TestFolders.StoreId("Home"), found.Candidates[1].StoreId);
        Assert.Contains(found.Advice!, a => a.Contains("ask the user", StringComparison.OrdinalIgnoreCase));

        FindFolderOutcome byPath = MailService.MatchFolders(tree, "Projects/2026", null);
        FolderCandidateView pathMatch = Assert.Single(byPath.Candidates);
        Assert.Equal("path", pathMatch.Match);
        Assert.Equal(TestFolders.FolderId("Work", "Projects/2026"), pathMatch.FolderId);
        Assert.Null(byPath.Advice);
    }

    [Fact]
    public void FindFolder_MatchesTheNameAsGiven_ASpaceAtEitherEndIncluded()
    {
        // Outlook keeps a folder name that begins or ends with a space (runbook section 8 item 30). find_folder
        // trimmed the name it was given, so such a folder was only ever a partial match of its own name -
        // measured on both kinds of test machine on 2026-12-15. The name is matched as given now.
        ComFolderTree tree = new ComFolderTree(
            new[]
            {
                Folder("Work", new[] { "Edge" }),
                Folder("Work", new[] { "Edge", "Fun " }),
                Folder("Work", new[] { "Edge", "Fun" }),
                Folder("Work", new[] { "Edge", " lead" }),
                Folder("Work", new[] { "Edge", "trail/" }),
            },
            stores: new[] { new ComStoreRoot("Work", "store-Work", TestFolders.RootEntryId("Work")) });

        FindFolderOutcome trailing = MailService.MatchFolders(tree, "Fun ", null);
        FolderCandidateView fun = Assert.Single(trailing.Candidates);
        Assert.Equal("exact", fun.Match);
        Assert.Equal("Edge/Fun ", fun.Folder);
        Assert.Equal("Fun ", trailing.Name);

        FindFolderOutcome leading = MailService.MatchFolders(tree, " lead", null);
        Assert.Equal("exact", Assert.Single(leading.Candidates).Match);

        // The name without its space is the other folder's, and still finds the spaced one as a partial match.
        FindFolderOutcome plain = MailService.MatchFolders(tree, "Fun", null);
        Assert.Equal(new[] { "exact", "partial" }, plain.Candidates.Select(c => c.Match).ToArray());
        Assert.Equal(new[] { "Edge/Fun", "Edge/Fun " }, plain.Candidates.Select(c => c.Folder).ToArray());

        Assert.Equal("exact", Assert.Single(MailService.MatchFolders(tree, "trail/", null).Candidates).Match);

        // A space the folder's name does not have is not dropped either: no folder is named " Edge".
        Assert.Empty(MailService.MatchFolders(tree, " Edge", null).Candidates);
        Assert.Throws<ArgumentException>(() => MailService.MatchFolders(tree, " ", null));
    }

    private static ComFolderInfo Folder(string store, IReadOnlyList<string> names)
    {
        string entryId = TestFolders.FolderEntryIdOfNames(store, names);
        return new ComFolderInfo(store, string.Join("/", names), names[^1], 1, 0, entryId);
    }

    [Fact]
    public void FindFolder_SaysWhenNothingMatches_AndCapsALongAnswerKeepingTheTotal()
    {
        FindFolderOutcome none = MailService.MatchFolders(Tree(("Work", "Inbox")), "Receipts", null);
        Assert.Empty(none.Candidates);
        Assert.Equal(0, none.Total);
        Assert.Contains(none.Advice!, a => a.Contains("create_folder", StringComparison.Ordinal));

        // Of a shared mailbox its server alone can have it, and then it is not to be made.
        FindFolderOutcome shared = MailService.MatchFolders(
            Tree(("Work", "Inbox")), "Receipts", new[] { new ComStoreDetail("Work", "store-Work", StoreTypes.DelegateMailbox, null) });
        Assert.EndsWith(". " + MailService.OnlyOnItsServer, Assert.Single(shared.Advice!), StringComparison.Ordinal);
        Assert.DoesNotContain("create_folder", shared.Advice![0], StringComparison.Ordinal);

        ComFolderTree many = Tree(Enumerable.Range(0, 12).Select(i => ("Work", "Box " + i)).ToArray());
        FindFolderOutcome capped = MailService.MatchFolders(many, "Box", null, cap: 5);
        Assert.Equal(5, capped.Candidates.Count);
        Assert.Equal(12, capped.Total);
        Assert.True(capped.Truncated);
        Assert.Throws<ArgumentException>(() => MailService.MatchFolders(many, "  ", null));
    }

    [Fact]
    public void AStoreTheProfileListsWithoutItsRoot_IsShownTheWayListAccountsShowsIt()
    {
        ComFolderTree tree = new ComFolderTree(
            new[] { new ComFolderInfo("Archive", "Old", "Old", 1, 0, TestFolders.FolderEntryId("Archive", "Old")) },
            stores: new[] { new ComStoreRoot("Archive", "0000000038A1BB1005E5101AA1BB08002B2A56C2AABBCCDD", TestFolders.RootEntryId("Archive")) });
        ComStoreDetail uncached = new ComStoreDetail("Archive", "0000000038A1BB1005E5101AA1BB08002B2A56C2AABBCCDD", 0, false);

        FindFolderOutcome found = MailService.MatchFolders(tree, "Old", new[] { uncached });

        string shown = Assert.Single(found.Candidates).StoreId!;
        Assert.Equal(MailService.StoreIdOf(uncached), shown);
        Assert.Equal('T', shown[0]);
    }

    [Fact]
    public void TwoFoldersOfOneNameSideBySide_AreBothOffered_EachByItsOwnId_AndNamedAsSharingAPath()
    {
        // Measured on the Exchange guest: two top-level "Conversation Action Settings" folders, one index
        // row for the path. find_folder must offer both, never merge them by path.
        const string Name = "Conversation Action Settings";
        ComFolderTree tree = new ComFolderTree(
            new[]
            {
                new ComFolderInfo("Work", Name, Name, 0, 0, TestFolders.FolderEntryId("Work", Name + "#1")),
                new ComFolderInfo("Work", Name, Name, 0, 0, TestFolders.FolderEntryId("Work", Name + "#2")),
            },
            stores: new[] { new ComStoreRoot("Work", "store-work", TestFolders.RootEntryId("Work")) });

        FindFolderOutcome found = MailService.MatchFolders(tree, Name, null);

        Assert.Equal(2, found.Candidates.Count);
        Assert.NotEqual(found.Candidates[0].FolderId, found.Candidates[1].FolderId);
        Assert.Contains(found.Advice!, a => a.Contains("side by side", StringComparison.Ordinal)
            && a.Contains("'" + Name + "' in 'Work'", StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ the store an ID names

    [Fact]
    public void PickStore_FindsTheOneStore_RefusesNone_AndResolvesOneMailboxSeenTwiceThroughItsKeptEntry()
    {
        ComStoreDetail work = TestFolders.WithRoot(new ComStoreDetail("Work", "store-work", 0, true));
        ComStoreDetail home = TestFolders.WithRoot(new ComStoreDetail("Home", "store-home", 3, null));
        Assert.True(OutlookIds.TryDecodeStoreId(TestFolders.StoreId("Work"), "store_id", out StoreIdParts? parts, out _));

        Assert.Same(work, MailService.PickStore(new[] { work, home }, parts!, "store_id"));

        ArgumentException none = Assert.Throws<ArgumentException>(() => MailService.PickStore(new[] { home }, parts!, "store_id"));
        Assert.Contains("No store in this Outlook profile has the ID", none.Message, StringComparison.Ordinal);
        Assert.Contains("'Home' (" + TestFolders.StoreId("Home") + ")", none.Message, StringComparison.Ordinal);

        // One mailbox seen through two stores answers to one ID, and is resolved through its kept entry - the
        // account's own store, not the delegate entry beside it - never refused (decided 2026-11-18). Two
        // different mailboxes answering one ID are still refused: T1/StoreTwinsTests.
        ComStoreDetail twin = new ComStoreDetail("Work (shared)", "store-twin", 1, true, rootFolderEntryId: work.RootFolderEntryId);
        Assert.Same(work, MailService.PickStore(new[] { twin, work }, parts!, "store_id"));
        Assert.Same(work, MailService.PickStore(new[] { work, twin }, parts!, "store_id"));
    }

    // ------------------------------------------------------------------ create_folder's rules

    [Theory]
    [InlineData(null)]
    [InlineData("   ")]
    [InlineData("tab\tname")]
    public void ANameThatCannotBeAFolderName_IsRefused(string? name)
    {
        Assert.Throws<ArgumentException>(() => MailService.ValidateFolderName(name));
    }

    [Fact]
    public void ASlashIsPartOfAName_AndTheLongestNameIsAllowed()
    {
        MailService.ValidateFolderName("Q3/Q4");
        MailService.ValidateFolderName(new string('x', MailService.FolderNameCharsCap));
        Assert.Throws<ArgumentException>(() => MailService.ValidateFolderName(new string('x', MailService.FolderNameCharsCap + 1)));
    }

    [Theory]
    [InlineData("TargetIsDeletedItems", "unchanged", "Deleted Items")]
    [InlineData("TargetIsOutbox", "unchanged", "Outbox")]
    [InlineData("TargetNotAMailFolder", "unchanged", "neither mail nor contacts")]
    [InlineData(SpecialFolderGuards.TargetPathUnreadable, "unchanged", "Outlook did not give every folder above it - and folders are not made in the bin. Nothing was created.")]
    [InlineData("HiddenFolder", "unchanged", "keeps for itself")]
    [InlineData("ParentFolderNotFound", "unchanged", "find_folder")]
    [InlineData("CreateFailed:COMException 0x80004005", "unchanged", "no folder of that name is there")]
    [InlineData("SiblingsUnreadable:the number of its folders: COMException 0x80040115", "unchanged", "could not all be read")]
    [InlineData("NotStarted:COMException 0x800706BA", "unchanged", "before the folder was made (COMException 0x800706BA). Nothing was created.")]
    [InlineData("CreateUnconfirmed:COMException 0x80004005", "unknown", "WHETHER A FOLDER NAMED 'New' WAS CREATED IS UNKNOWN")]
    [InlineData("COMException 0x80004005", "unknown", "find_folder")]
    public void EveryCreateFolderFailure_StatesItsOutcome(string error, string outcome, string fragment)
    {
        OperationOutcomeException failure = MailService.DescribeCreateFolderFailure(error, TestFolders.FolderId("Work", "Inbox"), "New");
        Assert.Equal(outcome, failure.Outcome);
        Assert.Contains(fragment, failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderThatExists_IsRefused_NamingItsId_AndOneMadeButUnreadable_IsApplied()
    {
        string existing = TestFolders.FolderEntryId("Work", "Projects");
        OperationOutcomeException exists = MailService.DescribeCreateFolderFailure(
            "FolderExists:" + existing, TestFolders.FolderId("Work", "Inbox"), "Projects");
        Assert.Equal(MutationOutcome.Unchanged, exists.Outcome);
        Assert.Contains(OutlookIds.FolderIdFromEntryId(existing)!, exists.Message, StringComparison.Ordinal);

        OperationOutcomeException made = MailService.DescribeCreateFolderFailure(
            "CreatedUnreadable:" + existing, TestFolders.FolderId("Work", "Inbox"), "Projects");
        Assert.Equal(MutationOutcome.Applied, made.Outcome);
        Assert.Contains("Do not create it again", made.Message, StringComparison.Ordinal);

        OperationOutcomeException existsWithoutId = MailService.DescribeCreateFolderFailure(
            "FolderExists:", TestFolders.FolderId("Work", "Inbox"), "Projects");
        Assert.Equal(MutationOutcome.Unchanged, existsWithoutId.Outcome);
        Assert.Contains("would not read - find_folder shows it", existsWithoutId.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderThatWasMadeAndDidNotReadBack_HasItsLineInTheAuditLog()
    {
        string made = TestFolders.FolderEntryId("Work", "Made " + Guid.NewGuid().ToString("N"));
        using MailService service = new(new DirectGateway(ForwardingSession.Create(
            (method, args) =>
            {
                if (method.Name == nameof(IOutlookSession.TryCreateFolder))
                {
                    ProxyArgs.SetOut(method, args, "error", "CreatedUnreadable:" + made);
                }

                return null;
            },
            defaultsForTheRest: true)));

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() => service.CreateFolder(TestFolders.FolderId("Work", "Inbox"), "Projects"));
        Assert.Equal(MutationOutcome.Applied, failure.Outcome);
        string line = Assert.Single(AuditLines.Of(made));
        Assert.Contains(" op=create_folder ", line, StringComparison.Ordinal);
        Assert.Contains(" folder=\"Projects\"", line, StringComparison.Ordinal);
        Assert.Contains("parentFolderId=\"" + TestFolders.FolderId("Work", "Inbox") + "\"", line, StringComparison.Ordinal);

        using (AuditLines.Lock())
        {
            failure = Assert.Throws<OperationOutcomeException>(() => service.CreateFolder(TestFolders.FolderId("Work", "Inbox"), "Projects"));
            Assert.Equal(MutationOutcome.Applied, failure.Outcome);
            Assert.Contains("audit line could not be written", failure.Message, StringComparison.Ordinal);
        }
    }

    // ------------------------------------------------------------------ the folder a window shows

    [Fact]
    public void AWindowThatShowsAnotherFolderThanTheOneAsked_IsNotAFolderShown()
    {
        FakeWindow moves = new(new FakeChildFolder("Inbox", "AA02"));
        Assert.Equal("AA05", OutlookComSession.ShowFolder(moves, new FakeChildFolder("Projects", "AA05"), out string? error)?.CurrentFolderEntryId);
        Assert.Null(error);

        FakeWindow late = new(new FakeChildFolder("Inbox", "AA02")) { MovesAfterReads = 3 };
        Assert.Equal("AA05", OutlookComSession.ShowFolder(late, new FakeChildFolder("Projects", "AA05"), out _)?.CurrentFolderEntryId);

        FakeWindow stays = new(new FakeChildFolder("Inbox", "AA02")) { MovesAfterReads = int.MaxValue };
        Assert.Null(OutlookComSession.ShowFolder(stays, new FakeChildFolder("Projects", "AA05"), out error));
        Assert.Contains("'\\\\Work\\Inbox'", error, StringComparison.Ordinal);
    }

    /// <summary>A window of Outlook's, which goes to the folder it is sent to once it was read so many times. Public: the product binds it dynamically.</summary>
    public sealed class FakeWindow
    {
        private FakeChildFolder _shown;
        private FakeChildFolder? _sentTo;
        private int _reads;

        public FakeWindow(FakeChildFolder shown) => _shown = shown;

        public int MovesAfterReads { get; init; }

        public string Caption => _shown.Name + " - Outlook";

        public int WindowState => 2;

        public object CurrentFolder
        {
            get
            {
                if (_sentTo != null && _reads++ >= MovesAfterReads)
                {
                    _shown = _sentTo;
                }

                return _shown;
            }

            set => _sentTo = (FakeChildFolder)value;
        }
    }

    // ------------------------------------------------------------------ create_folder's look at the parent's folders

    [Fact]
    public void AParentWhoseFoldersCouldNotBeRead_GetsNoFolder_SoAFolderAlreadyThereIsNeverReportedAsMade()
    {
        // The bug (found by stream 245, 2026-12-15): an unreadable list read as "no folder of this name", and when
        // Folders.Add then failed - as it does for a name the parent has - the folder found afterwards was reported
        // as made by this call, though it had been there all along. Now such a list refuses before anything is made.
        FakeFolderList countFails = new FakeFolderList(new FakeChildFolder("Projects", "AA01")) { CountFails = true, AddFails = true };
        (object? made, string? madeAnyway, string? error) = OutlookComSession.AddChildFolder(countFails, "Projects");
        Assert.Null(made);
        Assert.Null(madeAnyway);
        Assert.StartsWith("SiblingsUnreadable:the number of its folders: COMException", error, StringComparison.Ordinal);
        Assert.Equal(0, countFails.AddCalls);

        // One folder whose name will not read is the same: it could be the one of that name.
        FakeFolderList childFails = new FakeFolderList(new FakeChildFolder("Inbox", "AA02"), new FakeChildFolder(null, "AA03"));
        Assert.StartsWith("SiblingsUnreadable:the name of its folder 2 of 2", OutlookComSession.AddChildFolder(childFails, "Projects").Error, StringComparison.Ordinal);
        FakeFolderList itemFails = new FakeFolderList(new FakeChildFolder("Inbox", "AA02")) { FailingIndex = 1 };
        Assert.StartsWith("SiblingsUnreadable:its folder 1 of 1: COMException", OutlookComSession.AddChildFolder(itemFails, "Projects").Error, StringComparison.Ordinal);
        Assert.Equal(0, childFails.AddCalls + itemFails.AddCalls);
    }

    [Fact]
    public void AFolderOfThatName_IsFound_InAnyCase_EvenBesideOneThatWillNotRead_AndNothingIsMade()
    {
        FakeFolderList list = new FakeFolderList(new FakeChildFolder(null, "AA03"), new FakeChildFolder("projects", "AA04"));
        Assert.Equal((null, null, "FolderExists:AA04"), OutlookComSession.AddChildFolder(list, "Projects"));
        Assert.Equal(0, list.AddCalls);

        // Its entry id would not read: still there, and said so, never "no folder of this name".
        FakeFolderList noId = new FakeFolderList(new FakeChildFolder("Projects", null));
        Assert.Equal("FolderExists:", OutlookComSession.AddChildFolder(noId, "Projects").Error);

        // Whole names: a space at an end is part of the name.
        Assert.Equal(
            OutlookComSession.ChildFolderLookupKind.Absent,
            OutlookComSession.FindChildFolder(new FakeFolderList(new FakeChildFolder("Projects ", "AA05")), "Projects").Kind);
    }

    [Fact]
    public void AFailedAdd_IsMadeOnlyWhenTheFolderIsThereWhereNoneWas_AndUnknownWhenTheParentWillNotRead()
    {
        // The list read in full had no such folder, Add made it all the same and then failed: this call's.
        FakeFolderList madeAnyway = new FakeFolderList(new FakeChildFolder("Inbox", "AA02")) { AddFails = true, AddCreatesAnyway = "AA06" };
        Assert.Equal((null, "AA06", null), OutlookComSession.AddChildFolder(madeAnyway, "Projects"));

        // Nothing there afterwards: nothing was made.
        FakeFolderList notMade = new FakeFolderList(new FakeChildFolder("Inbox", "AA02")) { AddFails = true };
        Assert.StartsWith("CreateFailed:COMException", OutlookComSession.AddChildFolder(notMade, "Projects").Error, StringComparison.Ordinal);

        // The parent will not read afterwards: unknown, never "made" and never "not made".
        FakeFolderList unknown = new FakeFolderList(new FakeChildFolder("Inbox", "AA02")) { AddFails = true, CountFailsAfterAdd = true };
        (object? made, string? madeId, string? error) = OutlookComSession.AddChildFolder(unknown, "Projects");
        Assert.Null(made);
        Assert.Null(madeId);
        Assert.StartsWith("CreateUnconfirmed:COMException", error, StringComparison.Ordinal);

        // And the ordinary case: Add hands back the folder it made.
        FakeFolderList ordinary = new FakeFolderList(new FakeChildFolder("Inbox", "AA02"));
        (object? created, _, string? none) = OutlookComSession.AddChildFolder(ordinary, "Projects");
        Assert.Null(none);
        Assert.Equal("Projects", Assert.IsType<FakeChildFolder>(created).Name);
        Assert.Equal((1, OutlookComSession.OlFolderMailType), (ordinary.AddCalls, ordinary.AddedType));

        // Under a contacts folder it is one for contacts.
        Assert.Null(OutlookComSession.AddChildFolder(ordinary, "Clients", OutlookComSession.OlFolderContactsType).Error);
        Assert.Equal((2, 10), (ordinary.AddCalls, ordinary.AddedType));
    }

    /// <summary>
    /// A folder's <c>Folders</c> as <see cref="OutlookComSession.AddChildFolder"/> reads it, failing where it is told
    /// to with the COMException Outlook raises. Public: the product binds it dynamically.
    /// </summary>
    public sealed class FakeFolderList
    {
        private readonly List<FakeChildFolder> _children;

        public FakeFolderList(params FakeChildFolder[] children)
        {
            _children = children.ToList();
        }

        public bool CountFails { get; set; }

        public bool CountFailsAfterAdd { get; set; }

        public int? FailingIndex { get; set; }

        public bool AddFails { get; set; }

        /// <summary>When set, a failing Add leaves a folder of the asked name with this entry id behind.</summary>
        public string? AddCreatesAnyway { get; set; }

        public int AddCalls { get; private set; }

        public int AddedType { get; private set; }

        public int Count => CountFails || (CountFailsAfterAdd && AddCalls > 0)
            ? throw new System.Runtime.InteropServices.COMException("The operation failed.", unchecked((int)0x80040115))
            : _children.Count;

        public object this[int index] => index == FailingIndex
            ? throw new System.Runtime.InteropServices.COMException("The operation failed.", unchecked((int)0x80004005))
            : _children[index - 1];

        public object Add(string name, int type)
        {
            AddCalls++;
            AddedType = type;
            if (AddFails)
            {
                if (AddCreatesAnyway != null)
                {
                    _children.Add(new FakeChildFolder(name, AddCreatesAnyway));
                }

                throw new System.Runtime.InteropServices.COMException("Cannot create the folder.", unchecked((int)0x80004005));
            }

            FakeChildFolder made = new FakeChildFolder(name, "AA" + (_children.Count + 10).ToString(System.Globalization.CultureInfo.InvariantCulture));
            _children.Add(made);
            return made;
        }
    }

    /// <summary>One child folder: a name that is null when it will not read, and an entry id that may not read either.</summary>
    public sealed class FakeChildFolder
    {
        private readonly string? _entryId;

        public FakeChildFolder(string? name, string? entryId)
        {
            Name = name;
            _entryId = entryId;
        }

        public string? Name { get; }

        public string FolderPath => @"\\Work\" + Name;

        public string EntryID => _entryId
            ?? throw new System.Runtime.InteropServices.COMException("The property is not available.", unchecked((int)0x8004010F));
    }

    // ------------------------------------------------------------------ the retired arguments (Q135 (i))

    private static IDictionary<string, JsonElement> Arguments(object values)
    {
        return JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(JsonSerializer.Serialize(values))!;
    }

    [Theory]
    [InlineData("search", "store")]
    [InlineData("search", "folder")]
    [InlineData("thread", "store")]
    [InlineData("move_mail", "folder")]
    [InlineData("move_mail", "create_folder")]
    [InlineData("move_mail", "store")]
    [InlineData("list_folders", "store")]
    [InlineData("goto_folder", "store")]
    [InlineData("goto_folder", "folder")]
    [InlineData("show_search_results", "store")]
    [InlineData("show_search_results", "folder")]
    public void EveryRetiredArgument_IsRefused_NamingWhatReplacedIt(string tool, string argument)
    {
        string? refusal = RetiredArguments.Refusal(tool, Arguments(new Dictionary<string, object> { [argument] = "Projects/2026" }));

        Assert.NotNull(refusal);
        Assert.StartsWith(tool + " no longer takes '" + argument + "'", refusal, StringComparison.Ordinal);
        Assert.Contains(argument == "store" ? "store_id" : argument == "folder" ? "folder_id" : "create_folder(parent_id, name)", refusal, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("exhaustive")]
    [InlineData("resume_token")]
    public void AskingForTheFullScan_IsRefused_NeverAnsweredAsAnOrdinarySearch(string argument)
    {
        // The MCP server ignores an argument no tool has, so without the refusal a caller that asks for the
        // full scan gets an ordinary search and takes it for a complete one (question 260).
        object value = argument == "exhaustive" ? true : "scan-0123456789abcdef";
        string refusal = RetiredArguments.Refusal("search", Arguments(new Dictionary<string, object> { ["query"] = "x", [argument] = value }))!;

        Assert.StartsWith("search no longer takes '" + argument + "'", refusal, StringComparison.Ordinal);
        Assert.Contains("the full scan was removed", refusal, StringComparison.Ordinal);
        Assert.Contains("Nothing was searched", refusal, StringComparison.Ordinal);
        Assert.Contains("Search again without '" + argument + "'", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void ExhaustiveFalse_AskedForAnOrdinarySearch_AndAuditLogKeepsItsOwnToken()
    {
        Assert.Null(RetiredArguments.Refusal("search", Arguments(new { query = "x", exhaustive = false })));
        Assert.NotNull(RetiredArguments.Refusal("search", Arguments(new { query = "x", exhaustive = "false" })));
        Assert.Null(RetiredArguments.Refusal("audit_log", Arguments(new { resume_token = "t" })));
    }

    [Fact]
    public void AFolderPassedTheOldWay_IsToldWhichNameToAskFindFolderFor()
    {
        string refusal = RetiredArguments.Refusal("search", Arguments(new { query = "x", folder = "Clients/Acme" }))!;
        Assert.Contains("find_folder", refusal, StringComparison.Ordinal);
        Assert.Contains("\"Acme\"", refusal, StringComparison.Ordinal);
    }

    /// <summary>
    /// The one slow call a word prevents: all 9 calls without a mailbox in the logs of v3.1.0.325 took 17 to
    /// 37 s, where one mailbox usually takes a second or two.
    /// </summary>
    [Fact]
    public void ListFolders_AsksForOneMailbox()
    {
        string description = BudgetCompositionTests.ToolDescription(nameof(OutlookTools.ListFolders));

        Assert.Contains("Pass store_id to name the ONE mailbox you need", description, StringComparison.Ordinal);
        Assert.Contains(
            "Omit it only when you need the tree of every store",
            BudgetCompositionTests.ParameterDescription(nameof(OutlookTools.ListFolders), "store_id"),
            StringComparison.Ordinal);
    }

    [Fact]
    public void FindFolder_CarriesTheReadOnlyAnnotations_OnItsAttribute()
    {
        // Q136 (ii): it returns candidates and never acts - said in metadata as audit_log says it
        // (T3/MoveArchiveCiToolShapeTests pins the same four on the wire).
        ModelContextProtocol.Server.McpServerToolAttribute attribute = typeof(OutlookTools)
            .GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static)
            .Select(m => System.Reflection.CustomAttributeExtensions.GetCustomAttribute<ModelContextProtocol.Server.McpServerToolAttribute>(m))
            .Single(a => a?.Name == "find_folder")!;

        Assert.True(attribute.ReadOnly);
        Assert.False(attribute.Destructive);
        Assert.True(attribute.Idempotent);
        Assert.False(attribute.OpenWorld);
    }

    [Fact]
    public void TheNewArguments_AndOtherToolsAndNulls_PassUntouched()
    {
        Assert.Null(RetiredArguments.Refusal("search", Arguments(new { store_id = "S1", folder_id = "P1" })));
        Assert.Null(RetiredArguments.Refusal("read", Arguments(new { store = "x", folder = "y" })));
        Assert.Null(RetiredArguments.Refusal("search", Arguments(new Dictionary<string, object?> { ["store"] = null })));
        Assert.Null(RetiredArguments.Refusal(null, null));
    }
}
