// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Folder names holding the five characters that are percent-encoded in a Windows Search MAPI URL, <c>% / \ * ?</c>
/// (<see cref="MapiUrlSegment"/>), and folder names with a space or a <c>/</c> at either end.
/// <para>
/// For each character the first test prints what Outlook and the index do with it before it asserts anything: whether
/// Outlook takes it in a folder name at all; how the index spells the folder in an item's URL, in
/// <c>System.ItemFolderPathDisplay</c> and in <c>System.ItemPathDisplay</c>; the folder's own row; and which statement
/// shapes find the item. One nested folder puts two encoded segments in one path, and one name only looks like an escape
/// (<c>%2A</c>), which only a one-pass encoder and decoder get right.
/// </para>
/// <para>
/// It asserts, for every name Outlook took: the URL spells it exactly as <see cref="MapiUrlSegment.EncodePath"/> does; a
/// search of the folder finds the item in the index, with and without subfolders, and reports the folder by its real
/// name; and <c>read</c> opens the hit by its id or by the URL's own folder path. A name Outlook refuses is reported, not
/// failed, but a run in which no such name got as far as the index proves nothing and fails.
/// </para>
/// <para>
/// The edge names have two tests of their own: a folder whose name begins or ends with <c>/</c> or a space, or holds
/// <c>//</c>, and a folder with a trailing space inside another one. Each is searched by its ID through the index, and
/// printed by every tool that prints a folder, with its ID beside it.
/// </para>
/// <para>
/// Safety: every write goes to the hub, every item carries the tag and this run's marker, and every folder carries
/// <see cref="LiveOutlookTestMailer.TestFolderNamePrefix"/> and is made inside this test's own parent folder. All of it
/// is removed through the tested helpers, and the index is only read.
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveFolderNameEncodingTests
{
    /// <summary>
    /// How long the run waits for the index to take every seeded item in its new folder. A ceiling: on the indexed guest
    /// it takes seconds.
    /// </summary>
    private const int IndexWaitSeconds = 300;

    /// <summary>Gap between polls of that wait.</summary>
    private const int IndexPollSeconds = 3;

    /// <summary>
    /// Bound per statement for the wait's polls, far below the client's default: a lost poll costs one poll
    /// (<see cref="SeededCrawlPoll"/> says why that is right for a poll loop).
    /// </summary>
    private const int StatementTimeoutSeconds = 15;

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFolderNameEncodingTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    /// <summary>This test's own parent folder. It has no special character, so its plain name is its address.</summary>
    private static string Parent => LiveOutlookTestMailer.TestFolderNamePrefix + "-Enc";

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void FolderNamesWithPercentEncodedCharacters_AreSearchedByFolder_AndReportedByTheirOwnNames()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        string runTerm = "fnenc" + Marker;
        List<EncodingCase> cases = BuildCases(runTerm);
        List<string> entryIds = new();
        try
        {
            foreach (EncodingCase c in cases)
            {
                Seed(c, runTerm, entryIds);
            }

            ReadBackFolderNames(cases);

            IIndexClient client = IndexClientFactory.CreateAuto(out string providerReport);
            _output.WriteLine("index client: " + providerReport);
            string? hubPrefix = WaitForIndex(client, runTerm, cases, Parent);
            if (hubPrefix != null)
            {
                ReportFolderRows(client, hubPrefix, cases);
                IndexSearchService index = new IndexSearchService(client);
                foreach (EncodingCase c in cases.Where(c => c.ItemUrl != null))
                {
                    MeasureStatements(index, hubPrefix, c);
                }

                foreach (EncodingCase c in cases.Where(c => c.ItemUrl != null))
                {
                    SearchThroughTheProduct(c);
                }
            }

            foreach (EncodingCase c in cases)
            {
                _output.WriteLine(c.Describe());
            }

            AssertMeasuredBehaviour(cases);
        }
        finally
        {
            CleanUp(entryIds);
        }

        AssertHubClean();
    }

    // ------------------------------------------------------------------ edge names: '/' or a space at either end, '//'

    /// <summary>
    /// The index half of the edge names. Outlook keeps every one of them, and the index keeps them in the URL and the
    /// display path, but it matches no SCOPE that ends with a space. So the product scopes such a folder by its
    /// separator, or by its parent narrowed by its display path, and a parent whose own name ends with a space keeps its
    /// separator too. Each folder is searched by its ID, in the index only, with and without subfolders, and how the
    /// folder was found (its own index row, or Outlook) is printed.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void FolderNamesWithEdgeSlashesOrSpaces_AreSearchedByTheirIds_InTheIndex()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        string runTerm = "fnedgei" + Marker;
        List<EdgeCase> cases = BuildEdgeCases(runTerm);
        List<string> entryIds = new();
        try
        {
            SeedEdgeCases(cases, runTerm, entryIds);

            IIndexClient client = IndexClientFactory.CreateAuto(out string providerReport);
            _output.WriteLine("index client: " + providerReport);
            string? hubPrefix = WaitForIndex(client, runTerm, cases, EdgeParent);
            if (hubPrefix != null)
            {
                // The folders' own rows, by which a folder ID of a mail file is searched first, for the record: whether a
                // row's URL keeps a name's edge space or '/'.
                ListDirectory(client, hubPrefix + "/0/" + EdgeParent);
                EdgeCase? nested = cases.FirstOrDefault(c => c.Names.Count > 2 && c.Placed);
                if (nested != null)
                {
                    ListDirectory(client, hubPrefix + "/0/" + EdgeParent + "/" + MapiUrlSegment.Encode(nested.Names[1]));
                }

                foreach (EdgeCase c in cases.Where(c => c.ItemUrl != null))
                {
                    c.Recursive = ProbeFolder(c.Term, c.Subject, c.Path, () => c.FolderId!, includeSubfolders: true);
                    c.NonRecursive = ProbeFolder(c.Term, c.Subject, c.Path, () => c.FolderId!, includeSubfolders: false);
                }
            }

            foreach (EdgeCase c in cases)
            {
                _output.WriteLine(c.Describe());
            }

            Assert.True(
                cases.Any(c => c.ItemUrl != null),
                "PROVED NOTHING: no folder with an edge name got as far as the index - "
                + string.Join("; ", cases.Select(c => c.Label + ": " + (c.Refusal ?? (c.Placed ? "placed, never indexed" : "not placed")))));

            List<string> problems = new();
            foreach (EdgeCase c in cases.Where(c => c.Placed && c.ItemUrl == null))
            {
                problems.Add(c.Label + ": filed in its folder but not in the index after " + IndexWaitSeconds + " s");
            }

            foreach (EdgeCase c in cases.Where(c => c.ItemUrl != null))
            {
                string expectedSpelling = string.Join("/", c.KeptNames.Select(MapiUrlSegment.Encode));
                if (!string.Equals(c.UrlFolderSpelling, expectedSpelling, StringComparison.Ordinal))
                {
                    problems.Add(c.Label + ": the index spells the folder '" + c.UrlFolderSpelling + "', the encoder '" + expectedSpelling + "'");
                }

                Check(problems, c, "recursive, by its ID", c.Recursive, c.Path);
                Check(problems, c, "non-recursive, by its ID", c.NonRecursive, c.Path);
            }

            Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
        }
        finally
        {
            CleanUp(entryIds);
        }

        AssertHubClean();
    }

    /// <summary>
    /// The Outlook half of the edge names. It needs no index and so runs on both guests: whether Outlook keeps each name,
    /// and whether every tool that prints a folder prints its names joined by <c>/</c>, with its own ID beside it:
    /// list_folders, find_folder, read, and a move's <c>fromFolder</c> and <c>toFolder</c>. The move goes out to the
    /// parent and comes back by the <c>fromFolderId</c> it printed, the undo every move promises. A search of the folder
    /// finds the draft where the index holds the hub, and a hit read from Outlook is held to the same print; without an
    /// index that search is refused, which is asserted.
    /// <para>
    /// find_folder must offer each folder as an exact match of its own name, edge spaces included. And create_folder
    /// asked for a name the parent already has must refuse and name that folder's ID, for every case whose name the live
    /// tests' create_folder makes.
    /// </para>
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void FolderNamesWithEdgeSlashesOrSpaces_AreKeptAndPrintedByTheirNames_ThroughOutlook()
    {
        LiveOutlookTestMailer.DeleteTestFolders(Hub);

        string runTerm = "fnedgeo" + Marker;
        List<EdgeCase> cases = BuildEdgeCases(runTerm);
        List<string> entryIds = new();
        try
        {
            SeedEdgeCases(cases, runTerm, entryIds);

            string storeId = LiveIds.StoreId(Service, Hub);
            string parentId = LiveIds.FolderId(Service, Hub, EdgeParent);
            IReadOnlyList<FolderView> tree = LiveIds.Folders(Service, Hub);
            foreach (EdgeCase c in cases.Where(c => c.Placed))
            {
                c.Listed = tree.FirstOrDefault(f => SameId(f.FolderId, c.FolderId))?.Path;
                c.FindFolderMatch = Service.FindFolder(c.KeptNames[^1], storeId).Candidates
                    .FirstOrDefault(f => SameId(f.FolderId, c.FolderId))?.Match;

                ReadOutcome read = Service.Read(c.EntryId!, maxBodyChars: 0);
                c.ReadFolder = read.Folder;
                c.ReadFolderId = read.FolderId;

                c.SearchHit = FindHit(c);

                // The name again under the same parent: refused, naming the folder that is there. Only for the names the
                // live tests' create_folder makes, which start with the test-folder prefix; a second folder, were one
                // made, carries the prefix and goes with the cleanup.
                if (c.ParentFolderId != null && c.KeptName != null
                    && c.KeptName.StartsWith(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal))
                {
                    try
                    {
                        CreateFolderOutcome again = LiveIds.CreateTestFolder(Service, Hub, c.ParentFolderId, c.KeptName);
                        c.SecondCreate = "NOT REFUSED: create_folder made a second folder, " + again.FolderId;
                    }
                    catch (OperationOutcomeException ex)
                    {
                        c.SecondCreate = ex.Outcome + ": " + ex.Message;
                    }
                }

                MoveItemView moveOut = Assert.Single(Service.MoveMail(new[] { c.EntryId! }, parentId).Items);
                c.MoveOut = moveOut;
                if (moveOut.Ok && moveOut.NewEntryId != null)
                {
                    entryIds.Add(moveOut.NewEntryId);
                    c.EntryId = moveOut.NewEntryId;
                    MoveItemView moveBack = Assert.Single(Service.MoveMail(new[] { moveOut.NewEntryId }, moveOut.FromFolderId!).Items);
                    c.MoveBack = moveBack;
                    if (moveBack.Ok && moveBack.NewEntryId != null)
                    {
                        entryIds.Add(moveBack.NewEntryId);
                        c.EntryId = moveBack.NewEntryId;
                    }
                }
            }

            foreach (EdgeCase c in cases)
            {
                _output.WriteLine(c.Describe());
            }

            Assert.True(
                cases.Any(c => c.Placed),
                "PROVED NOTHING: no folder with an edge name was made - "
                + string.Join("; ", cases.Select(c => c.Label + ": " + (c.Refusal ?? "not placed"))));

            List<string> problems = new();
            foreach (EdgeCase c in cases.Where(c => c.Placed))
            {
                ExpectPrint(problems, c, "list_folders", c.Listed, c.FolderId);
                ExpectPrint(problems, c, "read", c.ReadFolder, c.ReadFolderId);
                ExpectPrint(problems, c, "move_mail's fromFolder", c.MoveOut?.FromFolder, c.MoveOut?.FromFolderId);
                ExpectPrint(problems, c, "move_mail's toFolder on the way back", c.MoveBack?.ToFolder, c.MoveBack?.ToFolderId);
                if (!string.Equals(c.FindFolderMatch, "exact", StringComparison.Ordinal))
                {
                    problems.Add(c.Label + ": find_folder offered the folder for its own name as '" + (c.FindFolderMatch ?? "nothing")
                        + "', not as an exact match");
                }

                if (c.SecondCreate != null
                    && (!c.SecondCreate.StartsWith(MutationOutcome.Unchanged + ": ", StringComparison.Ordinal)
                        || !c.SecondCreate.Contains("its folderId is " + c.FolderId, StringComparison.OrdinalIgnoreCase)))
                {
                    problems.Add(c.Label + ": create_folder for the name the parent has did not refuse naming the folder: " + c.SecondCreate);
                }

                if (c.SearchHit == null && LiveSearches.IndexHoldsTheHub(_fixture.Settings))
                {
                    problems.Add(c.Label + ": the search of its folder was answered, without the mail in it");
                }

                if (string.Equals(c.SearchHit?.Source, "live", StringComparison.Ordinal))
                {
                    ExpectPrint(problems, c, "the hit read from Outlook", c.SearchHit!.Folder, c.SearchHit.FolderId);
                }
            }

            if (!cases.Any(c => c.SecondCreate != null))
            {
                problems.Add("no case asked create_folder for a name its parent has - the refusal was not tried");
            }

            Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
        }
        finally
        {
            CleanUp(entryIds);
        }

        AssertHubClean();
    }

    /// <summary>The edge cases' own parent. It has no special character in its name, so it is made plainly.</summary>
    private static string EdgeParent => LiveOutlookTestMailer.TestFolderNamePrefix + "-Edge";

    /// <summary>
    /// Five edge names and the nested case, each inside <see cref="EdgeParent"/>, each carrying the test-folder prefix.
    /// </summary>
    private static List<EdgeCase> BuildEdgeCases(string runTerm)
    {
        string prefix = LiveOutlookTestMailer.TestFolderNamePrefix;
        return new List<EdgeCase>
        {
            new("leading slash", new[] { EdgeParent, "/" + prefix + " lead" }, runTerm + "lead"),
            new("trailing slash", new[] { EdgeParent, prefix + " trail/" }, runTerm + "trail"),
            new("double slash", new[] { EdgeParent, prefix + " a//b" }, runTerm + "double"),
            new("leading space", new[] { EdgeParent, " " + prefix + " lead space" }, runTerm + "lspace"),
            new("trailing space", new[] { EdgeParent, prefix + " trail space " }, runTerm + "tspace"),
            new("nested trailing space", new[] { EdgeParent, prefix + " outer ", prefix + " inner " }, runTerm + "nested"),
        };
    }

    /// <summary>
    /// One tagged draft per case, filed into the case's folder. A folder whose name starts with the test-folder prefix is
    /// made by the product's own create_folder, by its parent's ID, and the draft moved in by move_mail. The live tests'
    /// create_folder makes no other name, so one that begins with '/' or a space is made by
    /// <see cref="LiveOutlookTestMailer.FileTaggedItemInNewTestFolder"/>. Outlook refusing a name is recorded, and the
    /// draft stays in Drafts, where the tagged sweep removes it.
    /// </summary>
    private void SeedEdgeCases(List<EdgeCase> cases, string runTerm, List<string> entryIds)
    {
        string prefix = LiveOutlookTestMailer.TestFolderNamePrefix;
        string parentId = LiveIds.EnsureTestFolder(Service, Hub, EdgeParent);
        Dictionary<string, string> made = new(StringComparer.Ordinal);
        foreach (EdgeCase c in cases)
        {
            c.Subject = _fixture.TaggedSubject("edge folder name " + runTerm + " " + c.Term);
            DraftOutcome draft = Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: c.Subject,
                body: "Edge folder-name probe " + c.Term + " (Q99 follow-up, carried over).", display: false);
            Assert.False(string.IsNullOrEmpty(draft.EntryId));
            entryIds.Add(draft.EntryId);

            string leaf = c.Names[^1];
            if (!leaf.StartsWith(prefix, StringComparison.Ordinal))
            {
                TestFolderFiling filing = LiveOutlookTestMailer.FileTaggedItemInNewTestFolder(
                    Hub, Marker, draft.EntryId, c.Names.Take(c.Names.Count - 1).ToList(), leaf);
                if (filing.FolderCreated && filing.NewItemEntryId != null)
                {
                    c.Placed = true;
                    c.EntryId = filing.NewItemEntryId;
                    entryIds.Add(filing.NewItemEntryId);
                    c.FolderId = OutlookIds.FolderIdFromEntryId(filing.FolderEntryId);
                    c.ParentFolderId = parentId;
                    c.KeptName = filing.FolderName;
                    c.Creation = "Folders.Add made '" + filing.FolderName + "'";
                }
                else
                {
                    c.Refusal = "Folders.Add refused: " + filing.Error;
                }

                continue;
            }

            string currentId = parentId;
            for (int i = 1; i < c.Names.Count && c.Refusal == null; i++)
            {
                c.ParentFolderId = currentId;
                string key = string.Join("\u001F", c.Names.Take(i + 1));
                if (!made.TryGetValue(key, out string? id))
                {
                    try
                    {
                        CreateFolderOutcome folder = LiveIds.CreateTestFolder(Service, Hub, currentId, c.Names[i]);
                        id = folder.FolderId;
                        made[key] = id;
                        if (i == c.Names.Count - 1)
                        {
                            c.KeptName = folder.Name;
                        }
                    }
                    catch (Exception ex) when (ex is OperationOutcomeException or ArgumentException)
                    {
                        c.Refusal = "create_folder refused '" + c.Names[i] + "': " + ex.Message;
                        break;
                    }
                }

                currentId = id;
            }

            if (c.Refusal != null)
            {
                continue;
            }

            c.FolderId = currentId;
            MoveItemView item = Assert.Single(Service.MoveMail(new[] { draft.EntryId }, currentId).Items);
            if (item.Ok && item.NewEntryId != null)
            {
                c.Placed = true;
                c.EntryId = item.NewEntryId;
                entryIds.Add(item.NewEntryId);
                c.Creation = "create_folder made '" + c.KeptName + "', move_mail filed into its ID and printed '" + item.ToFolder + "'";
            }
            else
            {
                c.Refusal = "move_mail: " + item.Error + " (outcome " + (item.Outcome ?? "-") + ")";
            }
        }
    }

    /// <summary>The case's item as a search of its folder, by the folder's ID, finds it; null without an index, which refuses that search.</summary>
    private HitSummary? FindHit(EdgeCase c)
    {
        SearchRequest request = new() { Query = c.Term, FolderId = c.FolderId, IncludeSubfolders = false, Top = 10, SnippetChars = 0 };
        if (!LiveSearches.IndexHoldsTheHub(_fixture.Settings))
        {
            LiveSearches.AssertRefusedWithoutAnIndex(() => Service.Search(request), Hub);
            return null;
        }

        return Service.SearchWhenReady(request).Hits.FirstOrDefault(h => h.Subject == c.Subject);
    }

    /// <summary>A tool printed the case's folder as its names joined by '/', with the folder's own ID beside it.</summary>
    private static void ExpectPrint(List<string> problems, EdgeCase c, string where, string? printed, string? folderId)
    {
        if (!string.Equals(printed, c.Path, StringComparison.Ordinal))
        {
            problems.Add(c.Label + ": " + where + " printed '" + printed + "', expected '" + c.Path + "'");
        }

        if (!SameId(folderId, c.FolderId))
        {
            problems.Add(c.Label + ": " + where + " gave folder ID '" + folderId + "', the folder's is '" + c.FolderId + "'");
        }
    }

    private static bool SameId(string? a, string? b)
    {
        return a != null && b != null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    // ------------------------------------------------------------------ the cases

    /// <summary>
    /// One folder per character, one name mixing three of them, one name that only looks like an escape, a nested folder
    /// with two encoded segments in one path, and one name holding <c>/</c>, which the helper makes. Every folder name
    /// carries the test-folder prefix, so the cleanup finds it at any depth; the percent folder comes before the nested
    /// one, which is made inside it.
    /// </summary>
    private static List<EncodingCase> BuildCases(string runTerm)
    {
        string prefix = LiveOutlookTestMailer.TestFolderNamePrefix;
        string percent = prefix + " 50% off";
        return new List<EncodingCase>
        {
            new("%", new[] { Parent, percent }, runTerm + "pct"),
            new("*", new[] { Parent, prefix + " star*" }, runTerm + "star"),
            new("?", new[] { Parent, prefix + " why?" }, runTerm + "qmark"),
            new("\\", new[] { Parent, prefix + " back\\slash" }, runTerm + "bslash"),
            new("mixed % * ?", new[] { Parent, prefix + " 100%*? mix" }, runTerm + "mixed"),
            new("escape look-alike", new[] { Parent, prefix + " %2A not a star" }, runTerm + "lookalike"),
            new("nested", new[] { Parent, percent, prefix + " inner*?" }, runTerm + "nested"),
            new("/", new[] { Parent, prefix + " a/b" }, runTerm + "slash"),
        };
    }

    /// <summary>
    /// A tagged draft, filed into the case's folder by create_folder and move_mail, or by the helper for a name holding
    /// <c>/</c>. Outlook refusing the name is recorded, and the draft stays in Drafts, where the tagged sweep removes it.
    /// </summary>
    private void Seed(EncodingCase c, string runTerm, List<string> entryIds)
    {
        // The run's term finds every seed in one statement; the case's own term, last in the subject, tells them apart
        // and is what each search asks for.
        c.Subject = _fixture.TaggedSubject("folder-name encoding " + runTerm + " " + c.Term);
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), to: Hub, cc: null, subject: c.Subject,
            body: "Folder-name encoding probe " + c.Term + " (Q99 finding).", display: false);
        Assert.False(string.IsNullOrEmpty(draft.EntryId));
        entryIds.Add(draft.EntryId);

        if (!c.NeedsHelper)
        {
            MoveMailOutcome moved = Service.MoveMail(new[] { draft.EntryId }, LiveIds.EnsureTestFolder(Service, Hub, c.ProductPath));
            MoveItemView item = Assert.Single(moved.Items);
            if (item.Ok && item.NewEntryId != null)
            {
                c.Placed = true;
                c.EntryId = item.NewEntryId;
                entryIds.Add(item.NewEntryId);
                c.Creation = "create_folder made it, move_mail filed into its ID " + item.ToFolderId;
            }
            else
            {
                c.Refusal = "move_mail: " + item.Error + " (outcome " + (item.Outcome ?? "-") + ")";
            }

            return;
        }

        TestFolderFiling filing = LiveOutlookTestMailer.FileTaggedItemInNewTestFolder(
            Hub, Marker, draft.EntryId, c.Segments.Take(c.Segments.Count - 1).ToList(), c.Segments[^1]);
        if (filing.FolderCreated && filing.NewItemEntryId != null)
        {
            c.Placed = true;
            c.EntryId = filing.NewItemEntryId;
            entryIds.Add(filing.NewItemEntryId);
            c.Creation = "Folders.Add made '" + filing.FolderName + "'";
            c.ActualLeafName = filing.FolderName;
        }
        else
        {
            c.Refusal = "Folders.Add refused: " + filing.Error;
        }
    }

    /// <summary>
    /// Whether <c>list_folders</c> shows each folder under the name it was asked to get: a name Outlook silently changed
    /// is another measurement than one it kept.
    /// </summary>
    private void ReadBackFolderNames(List<EncodingCase> cases)
    {
        IReadOnlyList<FolderView> tree = LiveFolderProbe.FolderTree(Service, Hub);
        foreach (EncodingCase c in cases.Where(c => c.Placed))
        {
            string joined = string.Join("/", c.Segments);
            c.ListedByListFolders = tree.Any(f => string.Equals(f.Path, joined, StringComparison.Ordinal));
        }

        _output.WriteLine("list_folders under " + Parent + ": "
            + string.Join(" | ", tree.Where(f => f.Path.StartsWith(Parent + "/", StringComparison.Ordinal)).Select(f => f.Path)));
    }

    // ------------------------------------------------------------------ the index

    /// <summary>
    /// Polls the user's MAPI root for this run's items until each placed one has a row in its new folder under
    /// <paramref name="parent"/> (not the Drafts row it had first), or the time is up. Returns the hub's store prefix as
    /// the index spells it, read off the first such row, or null when none arrived.
    /// </summary>
    private string? WaitForIndex(IIndexClient client, string runTerm, IReadOnlyList<FolderCase> cases, string parent)
    {
        string userRoot = IndexSearchService.CurrentUserMapiRoot();
        string sql = "SELECT TOP 200 System.ItemUrl, System.Subject, System.ItemFolderPathDisplay, System.ItemPathDisplay, "
            + "System.ItemNameDisplay FROM SystemIndex WHERE SCOPE='" + userRoot + "' AND CONTAINS(System.Subject, '\""
            + runTerm + "\"')";
        string marker = "/0/" + parent + "/";
        string? hubPrefix = null;
        int completed = 0;
        int lost = 0;
        Stopwatch waited = Stopwatch.StartNew();
        while (true)
        {
            Stopwatch statement = Stopwatch.StartNew();
            try
            {
                foreach (IReadOnlyDictionary<string, object?> row in client.ExecuteRows(sql, 200, StatementTimeoutSeconds))
                {
                    string? url = IndexRows.Text(row, "System.ItemUrl");
                    string? subject = IndexRows.Text(row, "System.Subject");
                    if (url == null || subject == null || url.IndexOf(marker, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    FolderCase? c = cases.FirstOrDefault(k => subject.EndsWith(" " + k.Term, StringComparison.Ordinal));
                    if (c == null || c.ItemUrl != null)
                    {
                        continue;
                    }

                    c.ItemUrl = url;
                    c.ItemFolderPathDisplay = IndexRows.Text(row, "System.ItemFolderPathDisplay");
                    c.ItemPathDisplay = IndexRows.Text(row, "System.ItemPathDisplay");
                    c.IndexedAfter = waited.Elapsed;
                    if (hubPrefix == null && MapiItemUrl.TryParse(url, out MapiItemUrl? parsed) && parsed != null)
                    {
                        hubPrefix = parsed.StorePrefix;
                    }
                }

                completed++;
            }
            catch (Exception ex) when (ex is System.Data.OleDb.OleDbException && statement.Elapsed.TotalSeconds >= StatementTimeoutSeconds - 1)
            {
                lost++;
            }

            if (cases.Where(c => c.Placed).All(c => c.ItemUrl != null) || waited.Elapsed.TotalSeconds >= IndexWaitSeconds)
            {
                break;
            }

            Thread.Sleep(TimeSpan.FromSeconds(IndexPollSeconds));
        }

        _output.WriteLine(
            $"index wait: {waited.Elapsed.TotalSeconds:F0} s, {completed} completed poll(s), {lost} lost to the "
            + $"{StatementTimeoutSeconds}s bound; {cases.Count(c => c.ItemUrl != null)} of {cases.Count(c => c.Placed)} placed item(s) "
            + "found in their folders; hub prefix " + (hubPrefix ?? "(none)"));
        return hubPrefix;
    }

    /// <summary>
    /// The folders' own rows: a listing of this test's parent folder, and of the percent folder for the nested one, at
    /// the URL the parent's listing gave and not at a spelling assumed here. Printed only; the item rows carry the
    /// assertions.
    /// </summary>
    private void ReportFolderRows(IIndexClient client, string hubPrefix, List<EncodingCase> cases)
    {
        string parentUrl = hubPrefix + "/0/" + Parent;
        List<string> childUrls = ListDirectory(client, parentUrl);
        EncodingCase percent = cases[0];
        string? percentRow = childUrls.FirstOrDefault(u =>
            u.EndsWith("/" + MapiUrlSegment.Encode(percent.Segments[^1]), StringComparison.Ordinal)
            || u.EndsWith("/" + percent.Segments[^1], StringComparison.Ordinal));
        if (percentRow != null)
        {
            ListDirectory(client, percentRow);
        }
    }

    private List<string> ListDirectory(IIndexClient client, string directoryUrl)
    {
        List<string> urls = new();
        string sql = "SELECT TOP 100 System.ItemUrl, System.ItemNameDisplay, System.ItemFolderPathDisplay, System.ItemPathDisplay "
            + "FROM SystemIndex WHERE DIRECTORY='" + directoryUrl.Replace("'", "''", StringComparison.Ordinal) + "'";
        try
        {
            foreach (IReadOnlyDictionary<string, object?> row in client.ExecuteRows(sql, 100, StatementTimeoutSeconds))
            {
                string? url = IndexRows.Text(row, "System.ItemUrl");
                if (url == null)
                {
                    continue;
                }

                urls.Add(url);
                _output.WriteLine(
                    "row under '" + directoryUrl + "': url=" + url + " | name=" + IndexRows.Text(row, "System.ItemNameDisplay")
                    + " | folderPathDisplay=" + IndexRows.Text(row, "System.ItemFolderPathDisplay")
                    + " | pathDisplay=" + IndexRows.Text(row, "System.ItemPathDisplay"));
            }
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            _output.WriteLine("listing '" + directoryUrl + "' failed: " + ex.GetType().Name + ": " + ex.Message);
        }

        _output.WriteLine("listing '" + directoryUrl + "': " + urls.Count + " row(s)");
        return urls;
    }

    /// <summary>
    /// The statement shapes, each run straight against the index with the case's own term: the scope with the raw name
    /// (with subfolders, and with its folder path), the encoded scope, the encoded scope with the display path spelled as
    /// names and as the URL spells it, and the scope the product builds. Printed only.
    /// </summary>
    private void MeasureStatements(IndexSearchService index, string hubPrefix, EncodingCase c)
    {
        Assert.True(MapiItemUrl.TryParse(hubPrefix, out MapiItemUrl? hub) && hub != null);
        string rawPath = string.Join("/", c.Segments);
        string encodedPath = string.Join("/", c.Segments.Select(MapiUrlSegment.Encode));
        string rawScope = hubPrefix + "/0/" + rawPath;
        string encodedScope = hubPrefix + "/0/" + encodedPath;
        string displayNames = "/" + hub!.StoreDisplayName + "/" + rawPath;
        int hash = hub.StoreSegment.LastIndexOf("($", StringComparison.Ordinal);
        string hubAsSpelled = hash > 0 ? hub.StoreSegment[..hash].TrimEnd() : hub.StoreSegment;
        string displayUrlSpelling = "/" + hubAsSpelled + "/" + encodedPath;

        c.RawRecursive = Count(index, rawScope, null, c.Term);
        c.RawNonRecursive = Count(index, rawScope, new[] { displayNames }, c.Term);
        c.EncodedRecursive = Count(index, encodedScope, null, c.Term);
        c.EncodedWithDisplayNames = Count(index, encodedScope, new[] { displayNames }, c.Term);
        c.EncodedWithDisplayUrlSpelling = displayUrlSpelling == displayNames
            ? "(same as names)"
            : Count(index, encodedScope, new[] { displayUrlSpelling }, c.Term);

        if (!c.NeedsHelper)
        {
            FolderScopeResolution deep = FolderPathScopes.OfPrimary(hubPrefix, c.ProductPath, true);
            FolderScopeResolution own = FolderPathScopes.OfPrimary(hubPrefix, c.ProductPath, false);
            c.ResolverRecursive = Count(index, deep.Scope!, deep.FolderPaths, c.Term) + " via " + deep.Scope;
            c.ResolverNonRecursive = Count(index, own.Scope!, own.FolderPaths, c.Term)
                + " via " + own.Scope + " + " + string.Join(",", own.FolderPaths ?? Array.Empty<string>());
        }
    }

    private static string Count(IndexSearchService index, string scope, IReadOnlyList<string>? folderPaths, string term)
    {
        try
        {
            IndexSearchResult result = index.Search(new IndexQuery
            {
                Scope = scope,
                FolderPathsAnyOf = folderPaths,
                Words = SearchWords.Parse(term, "query"),
                Kinds = KindFilter.MessagesAndAttachments,
                Top = 10,
            });
            return result.Hits.Count.ToString(CultureInfo.InvariantCulture);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return "THREW " + ex.GetType().Name + ": " + ex.Message;
        }
    }

    // ------------------------------------------------------------------ the product

    /// <summary>
    /// The product end to end, from the index alone: a folder search, with and without subfolders, the folder the hit
    /// reports, and how <c>read</c> located it. A name holding <c>/</c> has no path of its own, because a path splits on
    /// it, so its item is searched for through its parent and by the folder's own ID.
    /// </summary>
    private void SearchThroughTheProduct(EncodingCase c)
    {
        if (c.NeedsHelper)
        {
            c.Recursive = Probe(c, Parent, includeSubfolders: true);
            c.DirectRequestOfASlashName = Probe(c, c.ProductPath, includeSubfolders: false);
            return;
        }

        c.Recursive = Probe(c, c.ProductPath, includeSubfolders: true);
        c.NonRecursive = Probe(c, c.ProductPath, includeSubfolders: false);

        if (c.Segments.Count > 2)
        {
            // The nested item from its PARENT's folder: in scope with subfolders, out without.
            string parentPath = string.Join("/", c.Segments.Take(c.Segments.Count - 1));
            c.FromParentWithSubfolders = Probe(c, parentPath, includeSubfolders: true);
            c.FromParentWithoutSubfolders = Probe(c, parentPath, includeSubfolders: false);
        }
    }

    private ProductProbe Probe(EncodingCase c, string folder, bool includeSubfolders) =>
        ProbeFolder(c.Term, c.Subject, folder, () => LiveIds.FolderId(Service, Hub, folder), includeSubfolders);

    /// <summary>
    /// One search of a folder by its ID, in the index only: whether the item came back, as what, how the folder was found
    /// (its own index row, or Outlook), and how read located the hit. <paramref name="folder"/> is the folder's path, for
    /// the record only.
    /// </summary>
    private ProductProbe ProbeFolder(string term, string subject, string folder, Func<string> folderId, bool includeSubfolders)
    {
        SearchOutcome outcome;
        try
        {
            outcome = Service.SearchWhenReady(new SearchRequest
            {
                Query = term,
                StoreId = LiveIds.StoreId(Service, Hub),
                FolderId = folderId(),
                IncludeSubfolders = includeSubfolders,
                IndexOnly = true,
                Top = 10,
                SnippetChars = 0,
            });
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            return new ProductProbe(folder, includeSubfolders, false, null, null, null, "THREW " + ex.GetType().Name + ": " + ex.Message);
        }

        string? foundVia = outcome.Scope?.FolderFoundVia;
        HitSummary? hit = outcome.Hits.FirstOrDefault(h => h.Subject == subject);
        if (hit == null)
        {
            return new ProductProbe(folder, includeSubfolders, false, null, null, null, null, foundVia);
        }

        string? locatedVia;
        try
        {
            locatedVia = Service.Read(hit.Id, maxBodyChars: 0).LocatedVia;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            locatedVia = "THREW " + ex.GetType().Name + ": " + ex.Message;
        }

        return new ProductProbe(folder, includeSubfolders, true, hit.Folder, hit.Source, locatedVia, null, foundVia);
    }

    // ------------------------------------------------------------------ the verdict

    private void AssertMeasuredBehaviour(List<EncodingCase> cases)
    {
        List<EncodingCase> exercised = cases.Where(c => c.ItemUrl != null).ToList();
        Assert.True(
            exercised.Count > 0,
            "PROVED NOTHING: no folder name holding one of % / \\ * ? got as far as the index - "
            + string.Join("; ", cases.Select(c => c.Label + ": " + (c.Refusal ?? (c.Placed ? "placed, never indexed" : "not placed")))));

        List<string> problems = new();
        foreach (EncodingCase c in cases.Where(c => c.Placed && c.ItemUrl == null))
        {
            problems.Add(c.Label + ": filed in its folder but not in the index after " + IndexWaitSeconds + " s");
        }

        foreach (EncodingCase c in exercised)
        {
            string expectedSpelling = string.Join("/", c.Segments.Select(MapiUrlSegment.Encode));
            if (!string.Equals(c.UrlFolderSpelling, expectedSpelling, StringComparison.Ordinal))
            {
                problems.Add(c.Label + ": the index spells the folder '" + c.UrlFolderSpelling + "', the encoder '" + expectedSpelling + "'");
            }

            string reportedFolder = string.Join("/", c.Segments);
            Check(problems, c, "recursive", c.Recursive, reportedFolder);
            if (!c.NeedsHelper)
            {
                Check(problems, c, "non-recursive", c.NonRecursive, reportedFolder);
            }
            else
            {
                Check(problems, c, "by its own ID", c.DirectRequestOfASlashName, reportedFolder);
            }

            if (c.FromParentWithSubfolders != null)
            {
                Check(problems, c, "from its parent with subfolders", c.FromParentWithSubfolders, reportedFolder);
                if (c.FromParentWithoutSubfolders?.Found == true)
                {
                    problems.Add(c.Label + ": found from its parent WITHOUT subfolders - the non-recursive bound did not hold");
                }
            }
        }

        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
    }

    private void Check(List<string> problems, FolderCase c, string shape, ProductProbe? probe, string reportedFolder)
    {
        if (probe == null || !probe.Found)
        {
            problems.Add(c.Label + ": the product's " + shape + " folder search did not find the item (" + probe + ")");
            return;
        }

        if (!string.Equals(probe.HitFolder, reportedFolder, StringComparison.Ordinal))
        {
            problems.Add(c.Label + ": " + shape + " hit reports folder '" + probe.HitFolder + "', expected '" + reportedFolder + "'");
        }

        if (probe.LocatedVia is not ("entryId" or "urlSegments"))
        {
            problems.Add(c.Label + ": " + shape + " hit was located via '" + probe.LocatedVia + "', neither by its id nor by the URL's own folder path");
        }

        // A data file opens a hit by its id. Exchange does not, and there the folder names in the address are the only
        // way.
        Assert.True(MapiItemUrl.TryParse(c.ItemUrl, out MapiItemUrl? address));
        int found = _fixture.VerifySession.FindMails(Hub, null, address!.FolderSegments, new ComMailMarks(c.Subject, null, null, null, null), out string? error).Count;
        if (found != 1)
        {
            problems.Add(c.Label + ": " + found + " of its mail in the folder that the names in its address lead to (" + error + ")");
        }
    }

    // ------------------------------------------------------------------ cleanup (as LiveFolderScopeTests)

    private void CleanUp(List<string> entryIds) => _fixture.CleanUpHub(entryIds);

    private void AssertHubClean() => _fixture.AssertHubClean(_output.WriteLine);

    /// <summary>
    /// One product search: whether the item came back, as what, how read located it, and how the search found the folder
    /// in the index (<see cref="SearchScopeInfo.FolderFoundVia"/>).
    /// </summary>
    private sealed record ProductProbe(
        string Folder, bool IncludeSubfolders, bool Found, string? HitFolder, string? Source, string? LocatedVia,
        string? Error, string? FolderFoundVia = null)
    {
        public override string ToString()
        {
            return "folder='" + Folder + "' subfolders=" + IncludeSubfolders + ": "
                + (Error ?? (Found
                    ? "FOUND, hit folder='" + HitFolder + "' source=" + Source + " locatedVia=" + LocatedVia
                    : "not found"))
                + (FolderFoundVia != null ? " [folder found via " + FolderFoundVia + "]" : string.Empty);
        }
    }

    /// <summary>What every folder case carries: its item, and where the index has it.</summary>
    private abstract class FolderCase
    {
        protected FolderCase(string label, string term)
        {
            Label = label;
            Term = term;
        }

        public string Label { get; }

        /// <summary>The case's own term, last in its item's subject; what each search asks for.</summary>
        public string Term { get; }

        public string Subject { get; set; } = string.Empty;

        public string? EntryId { get; set; }

        public bool Placed { get; set; }

        public string? Creation { get; set; }

        public string? Refusal { get; set; }

        public string? ItemUrl { get; set; }

        public string? ItemFolderPathDisplay { get; set; }

        public string? ItemPathDisplay { get; set; }

        public TimeSpan? IndexedAfter { get; set; }

        /// <summary>
        /// The folder path exactly as the index spells it in the item's URL: everything between <c>/0/</c> and the
        /// encoded EntryID.
        /// </summary>
        public string? UrlFolderSpelling
        {
            get
            {
                if (ItemUrl == null)
                {
                    return null;
                }

                int start = ItemUrl.IndexOf("/0/", StringComparison.Ordinal);
                int end = ItemUrl.LastIndexOf('/');
                return start < 0 || end <= start + 3 ? null : ItemUrl.Substring(start + 3, end - start - 3);
            }
        }
    }

    /// <summary>One folder with an edge name, and everything the two edge tests read about it.</summary>
    private sealed class EdgeCase : FolderCase
    {
        public EdgeCase(string label, IReadOnlyList<string> names, string term)
            : base(label, term)
        {
            Names = names;
        }

        /// <summary>Folder names from the store root down, as Outlook is asked to name them.</summary>
        public IReadOnlyList<string> Names { get; }

        /// <summary>The name Outlook gave the case's own folder, read back after it was made.</summary>
        public string? KeptName { get; set; }

        /// <summary><see cref="Names"/> with the last as Outlook kept it.</summary>
        public IReadOnlyList<string> KeptNames => Names.Take(Names.Count - 1).Append(KeptName ?? Names[^1]).ToList();

        /// <summary>The folder as every tool should print it: <see cref="KeptNames"/> joined by '/'.</summary>
        public string Path => string.Join("/", KeptNames);

        /// <summary>The folder's ID, from create_folder or from the entry id the helper read.</summary>
        public string? FolderId { get; set; }

        /// <summary>The ID of the folder the case's folder was made in.</summary>
        public string? ParentFolderId { get; set; }

        /// <summary>What create_folder answered when asked for the case's name again under the same parent.</summary>
        public string? SecondCreate { get; set; }

        public ProductProbe? Recursive { get; set; }

        public ProductProbe? NonRecursive { get; set; }

        public string? Listed { get; set; }

        /// <summary>How find_folder offered the folder for its own name (<c>exact</c>, <c>path</c>, <c>partial</c>), or null.</summary>
        public string? FindFolderMatch { get; set; }

        public string? ReadFolder { get; set; }

        public string? ReadFolderId { get; set; }

        /// <summary>What a search of the folder found; null without an index.</summary>
        public HitSummary? SearchHit { get; set; }

        public MoveItemView? MoveOut { get; set; }

        public MoveItemView? MoveBack { get; set; }

        public string Describe()
        {
            return "edge case '" + Label + "': requested [" + string.Join(" > ", Names.Select(n => "'" + n + "'")) + "]"
                + (Placed ? " -> " + Creation + ", folder ID " + FolderId : " -> REFUSED: " + Refusal)
                + Environment.NewLine + "    url folder spelling: " + (UrlFolderSpelling ?? "(no row)")
                + (IndexedAfter.HasValue ? " (in the index after " + IndexedAfter.Value.TotalSeconds.ToString("F0", CultureInfo.InvariantCulture) + " s)" : string.Empty)
                + Environment.NewLine + "    ItemFolderPathDisplay: '" + (ItemFolderPathDisplay ?? "-") + "'"
                + Environment.NewLine + "    by ID: recursive " + (Recursive?.ToString() ?? "-") + "; non-recursive " + (NonRecursive?.ToString() ?? "-")
                + Environment.NewLine + "    list_folders '" + (Listed ?? "-") + "'; find_folder " + (FindFolderMatch ?? "-")
                + "; read '" + (ReadFolder ?? "-") + "' (" + (ReadFolderId ?? "-") + ")"
                + Environment.NewLine + "    search hit " + DescribeHit(SearchHit)
                + Environment.NewLine + "    move out: " + DescribeMove(MoveOut) + "; move back: " + DescribeMove(MoveBack)
                + (SecondCreate != null ? Environment.NewLine + "    create_folder again: " + SecondCreate : string.Empty);
        }

        private static string DescribeHit(HitSummary? hit) =>
            hit == null ? "-" : "'" + hit.Folder + "' (" + hit.FolderId + ", " + hit.Source + ")";

        private static string DescribeMove(MoveItemView? move) =>
            move == null
                ? "-"
                : move.Ok
                    ? "from '" + move.FromFolder + "' (" + move.FromFolderId + ") to '" + move.ToFolder + "' (" + move.ToFolderId + ")"
                    : "FAILED " + move.Error + " (outcome " + (move.Outcome ?? "-") + ")";
    }

    /// <summary>One folder name under test, and everything measured about it.</summary>
    private sealed class EncodingCase : FolderCase
    {
        public EncodingCase(string label, IReadOnlyList<string> segments, string term)
            : base(label, term)
        {
            Segments = segments;
        }

        /// <summary>Folder names from the store root down, as Outlook is asked to name them.</summary>
        public IReadOnlyList<string> Segments { get; }

        /// <summary>A name holding '/' splits a path in two, so the helper makes it.</summary>
        public bool NeedsHelper => Segments.Any(s => s.IndexOf('/') >= 0);

        /// <summary>The folder's path, its names joined by <c>/</c>.</summary>
        public string ProductPath => string.Join("/", Segments);

        public string? ActualLeafName { get; set; }

        public bool? ListedByListFolders { get; set; }

        public string? RawRecursive { get; set; }

        public string? RawNonRecursive { get; set; }

        public string? EncodedRecursive { get; set; }

        public string? EncodedWithDisplayNames { get; set; }

        public string? EncodedWithDisplayUrlSpelling { get; set; }

        public string? ResolverRecursive { get; set; }

        public string? ResolverNonRecursive { get; set; }

        public ProductProbe? Recursive { get; set; }

        public ProductProbe? NonRecursive { get; set; }

        public ProductProbe? FromParentWithSubfolders { get; set; }

        public ProductProbe? FromParentWithoutSubfolders { get; set; }

        public ProductProbe? DirectRequestOfASlashName { get; set; }

        public string Describe()
        {
            return "case '" + Label + "': requested [" + string.Join(" > ", Segments) + "]"
                + (Placed
                    ? " -> " + Creation + (ActualLeafName != null ? " (actual name '" + ActualLeafName + "')" : string.Empty)
                        + "; list_folders lists it: " + (ListedByListFolders?.ToString() ?? "-")
                    : " -> REFUSED: " + Refusal)
                + Environment.NewLine + "    url folder spelling: " + (UrlFolderSpelling ?? "(no row)")
                + (IndexedAfter.HasValue ? " (in the index after " + IndexedAfter.Value.TotalSeconds.ToString("F0", CultureInfo.InvariantCulture) + " s)" : string.Empty)
                + Environment.NewLine + "    item url: " + (ItemUrl ?? "-")
                + Environment.NewLine + "    ItemFolderPathDisplay: " + (ItemFolderPathDisplay ?? "-")
                + Environment.NewLine + "    ItemPathDisplay: " + (ItemPathDisplay ?? "-")
                + Environment.NewLine + "    statements: raw scope " + (RawRecursive ?? "-") + ", raw scope + names " + (RawNonRecursive ?? "-")
                + ", encoded scope " + (EncodedRecursive ?? "-") + ", encoded + display as names " + (EncodedWithDisplayNames ?? "-")
                + ", encoded + display as url spelling " + (EncodedWithDisplayUrlSpelling ?? "-")
                + Environment.NewLine + "    resolver: recursive " + (ResolverRecursive ?? "-") + "; non-recursive " + (ResolverNonRecursive ?? "-")
                + Environment.NewLine + "    product: recursive " + (Recursive?.ToString() ?? "-")
                + "; non-recursive " + (NonRecursive?.ToString() ?? "-")
                + (FromParentWithSubfolders != null ? "; from parent with subfolders " + FromParentWithSubfolders : string.Empty)
                + (FromParentWithoutSubfolders != null ? "; from parent without subfolders " + FromParentWithoutSubfolders : string.Empty)
                + (DirectRequestOfASlashName != null ? "; asked for directly " + DirectRequestOfASlashName : string.Empty);
        }
    }
}
