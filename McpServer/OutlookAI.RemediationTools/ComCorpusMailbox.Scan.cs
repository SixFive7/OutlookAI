// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// Finding the corpus items a store holds. Read-only.
public static partial class ComCorpusMailbox
{
    /// <summary>Default-folder ids whose direct children a scan looks through for created folders.</summary>
    private static readonly int[] CreatedFolderParentIds = { 6, 5 };

    /// <summary>Default-folder id for Junk Email; a PST often has no such default folder.</summary>
    private const int JunkFolderId = 23;

    /// <summary>
    /// The folders a corpus scan walks. Deleted Items comes last, because an item deleted from any other folder
    /// moves there.
    /// <para>
    /// Drafts (16) and the Outbox (4) are in the set because Outlook files unsent items there. Without them
    /// <c>corpus-reindex</c>, the way back after a lost manifest, and the count of what a teardown left would
    /// both miss every item that landed there.
    /// </para>
    /// </summary>
    private static readonly int[] ScanFolderIds = { DraftsFolderId, 6, 5, JunkFolderId, 4, 3 };

    /// <summary>One corpus item found by a read-only scan.</summary>
    /// <param name="Ordinal">Ordinal parsed out of the subject.</param>
    /// <param name="EntryId">Its EntryID right now.</param>
    /// <param name="FolderId">
    /// The default-folder id it was found under. For an item in a stand-in - a folder the builder made
    /// because the store has no such default folder - this is the id of the folder it stands in for, so a
    /// census can compare it with the plan, which speaks in default-folder ids only.
    /// </param>
    public sealed record ScanRow(int Ordinal, string EntryId, int FolderId);

    /// <summary>
    /// What one read-only scan of a store found: the corpus items, and how many items carry the other,
    /// older corpus tag.
    /// </summary>
    /// <param name="Items">Items whose subject parses as the current corpus's.</param>
    /// <param name="LegacyTagged">
    /// Items carrying <see cref="CorpusPlan.LegacySubjectTag"/> and this corpus's per-item tag. They are
    /// counted and never returned as items, because this tool deletes none of them; the count lets it say
    /// that it cannot address that corpus.
    /// </param>
    public sealed record ScanResult(IReadOnlyList<ScanRow> Items, int LegacyTagged)
    {
        /// <summary>
        /// Every folder the scan found that a build created - a stand-in for a missing default folder, or a
        /// population's subfolder - whether the manifest records it or not. <c>corpus-reindex</c> writes them
        /// into a recovered manifest, so a teardown can remove the folders as well as the items after the
        /// original manifest is lost.
        /// </summary>
        public IReadOnlyList<CorpusManifestFolder> Folders { get; init; } = Array.Empty<CorpusManifestFolder>();
    }

    /// <summary>
    /// Read-only: every item in the store whose subject parses as belonging to <paramref name="corpusId"/>, and
    /// how many carry the legacy corpus tag. <c>corpus-reindex</c> reports it.
    /// </summary>
    public static ScanResult Scan(
        string storeDisplayName, string corpusId, CorpusManifest? manifest, CorpusPopulation? population = null)
    {
        return WithCorpusStore<ScanResult>(
            "corpus scan",
            null,
            storeDisplayName,
            "the corpus scan",
            (ns, store, checkpoint) =>
            {
                return ScanStore(store!, manifest, corpusId, checkpoint, population);
            });
    }

    /// <summary>
    /// The default folders a scan walks: <see cref="ScanFolderIds"/>, and for a population with undated items,
    /// or the probe that makes them, also the Calendar, Contacts and Tasks those items live in. Deleted Items
    /// stays last. Pure, so T1 checks the order.
    /// </summary>
    public static IReadOnlyList<int> ScanFolderIdsFor(IEnumerable<int>? extraFolderIds)
    {
        var ids = ScanFolderIds.Where(id => id != CorpusPlan.DeletedItemsFolderId).ToList();
        foreach (int extra in extraFolderIds ?? Enumerable.Empty<int>())
        {
            if (!ids.Contains(extra) && extra != CorpusPlan.DeletedItemsFolderId)
            {
                ids.Add(extra);
            }
        }

        ids.Add(CorpusPlan.DeletedItemsFolderId);
        return ids;
    }

    private static ScanResult ScanStore(
        dynamic store,
        CorpusManifest? manifest,
        string corpusId,
        ComStaCheckpoint checkpoint,
        CorpusPopulation? population = null,
        bool walkCreatedFolders = true,
        IReadOnlyList<int>? extraFolderIds = null)
    {
        var rows = new List<ScanRow>();
        var createdFolders = new List<CorpusManifestFolder>();
        var walkedFolderIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int legacyTagged = 0;
        List<int> undated = (population?.UndatedFolderIds ?? Array.Empty<int>())
            .Concat(extraFolderIds ?? Array.Empty<int>())
            .Distinct()
            .ToList();
        IReadOnlyList<int> scanIds = ScanFolderIdsFor(undated);
        foreach (int folderId in checkpoint.Steps(scanIds, "scan folder"))
        {
            dynamic? folder = null;
            try
            {
                // Found visible without the lookup that would create it: on a PST, GetDefaultFolder creates a
                // default folder the store lacks, and a scan may create nothing. A folder that is absent,
                // unreadable or invisible is skipped here; its stand-in is walked below, by name.
                try
                {
                    folder = ResolveVisibleDefaultFolder((object)store, folderId, out _, out _);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    continue;
                }

                if (folder == null)
                {
                    continue;
                }

                CollectCorpusItems(folder!, folderId, corpusId, rows, ref legacyTagged, checkpoint);
            }
            finally
            {
                Release(folder);
            }
        }

        // The stand-ins - the root children the build files a folder's items in when the store has no visible
        // default folder of that kind - are walked by name, so the residue purge, which walks no other created
        // folder, still finds a probe item left in one. They are noted as walked, so neither loop below walks
        // one again.
        CollectStandIns((object)store, scanIds, corpusId, rows, createdFolders, walkedFolderIds, ref legacyTagged, checkpoint);

        foreach (CorpusManifestFolder created in checkpoint.Steps(
            manifest?.Folders ?? (IReadOnlyList<CorpusManifestFolder>)Array.Empty<CorpusManifestFolder>(),
            "scan created folder"))
        {
            if (walkedFolderIds.Contains(created.EntryId))
            {
                continue;
            }

            dynamic? folder = null;
            try
            {
                folder = store.Session.GetFolderFromID(created.EntryId);
                // Under the id of the folder the stand-in replaces: a census compares where an item is with
                // where the plan puts it, and a Junk Email item in the Junk Email stand-in is where it belongs.
                CollectCorpusItems(folder!, created.FolderId, corpusId, rows, ref legacyTagged, checkpoint);
                walkedFolderIds.Add(created.EntryId);
                createdFolders.Add(created);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                // The folder is gone: nothing to collect.
            }
            finally
            {
                Release(folder);
            }
        }

        // Every created folder the manifest does not record, which is all of them in a corpus-reindex. Created
        // folders are the stand-ins under the store root and a population's subfolders under the Inbox and Sent
        // Items, and each carries CreatedFolderPrefix. Without this a reindex of a population would miss the
        // items in its subfolders, and a teardown could never remove them.
        //
        // The residue purge skips it: a probe item is only created in a default folder or its stand-in, and
        // only soft-deleted into Deleted Items.
        if (walkCreatedFolders)
        {
            CollectUnrecordedCreatedFolders(
                store, corpusId, population, rows, createdFolders, walkedFolderIds, ref legacyTagged, checkpoint);
        }

        return new ScanResult(rows, legacyTagged) { Folders = createdFolders };
    }

    /// <summary>
    /// Walks the direct children of the store root, the Inbox and Sent Items for folders whose name carries
    /// <see cref="CorpusManifest.CreatedFolderPrefix"/> and that were not walked yet, collects their corpus
    /// items, and reports each folder. Read-only.
    /// </summary>
    private static void CollectUnrecordedCreatedFolders(
        dynamic store,
        string corpusId,
        CorpusPopulation? population,
        List<ScanRow> rows,
        List<CorpusManifestFolder> createdFolders,
        HashSet<string> walkedFolderIds,
        ref int legacyTagged,
        ComStaCheckpoint checkpoint)
    {
        // The root, and each parent of a population's subfolders - the visible default folder and its stand-in
        // - found without creating anything.
        var parents = new List<(int? ParentId, bool StandIn)> { (null, false) };
        foreach (int id in CreatedFolderParentIds)
        {
            parents.Add((id, false));
            parents.Add((id, true));
        }

        foreach ((int? parentId, bool standIn) in checkpoint.Steps(parents, "scan created-folder parent"))
        {
            dynamic? parent = null;
            dynamic? children = null;
            try
            {
                try
                {
                    if (parentId == null)
                    {
                        parent = store.GetRootFolder();
                    }
                    else if (!standIn)
                    {
                        parent = ResolveVisibleDefaultFolder((object)store, parentId.Value, out _, out _);
                    }
                    else
                    {
                        parent = ResolveTargetFolder((object)store, parentId.Value, create: false, out bool isStandIn, out _);
                        if (parent != null && !isStandIn)
                        {
                            // The default folder itself, which the entry that is not a stand-in covers.
                            Release(parent);
                            parent = null;
                        }
                    }

                    if (parent == null)
                    {
                        continue;
                    }

                    children = parent!.Folders;
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    continue;
                }

                int count = TryReadStruct(() => (int)children!.Count) ?? 0;
                for (int i = 1; i <= count && checkpoint.Step("scan created folder"); i++)
                {
                    dynamic? child = null;
                    try
                    {
                        child = children![i];
                        string? name = TryRead<string>(() => (string)child!.Name);
                        string? entryId = TryRead<string>(() => (string)child!.EntryID);
                        if (name == null || entryId == null
                            || !name.Contains(CorpusManifest.CreatedFolderPrefix, StringComparison.Ordinal)
                            || walkedFolderIds.Contains(entryId))
                        {
                            continue;
                        }

                        int folderId = CorpusFolderIds.ForCreatedFolder(parentId, name, population);
                        CollectCorpusItems(child!, folderId, corpusId, rows, ref legacyTagged, checkpoint);
                        walkedFolderIds.Add(entryId);
                        createdFolders.Add(new CorpusManifestFolder(entryId, name, folderId));
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        // A child that cannot be opened is skipped; the scan does not report it.
                    }
                    finally
                    {
                        Release(child);
                    }
                }
            }
            finally
            {
                Release(children);
                Release(parent);
            }
        }
    }

    /// <summary>
    /// Walks the stand-in of each default folder in <paramref name="folderIds"/> - the root child named
    /// <see cref="CorpusFolderIds.StandInName"/> - that has not been walked yet, collects its corpus items
    /// under that folder id, and reports the folder. Read-only: it lists the root's children and asks for no
    /// folder by id.
    /// </summary>
    private static void CollectStandIns(
        object storeObject,
        IReadOnlyList<int> folderIds,
        string corpusId,
        List<ScanRow> rows,
        List<CorpusManifestFolder> createdFolders,
        HashSet<string> walkedFolderIds,
        ref int legacyTagged,
        ComStaCheckpoint checkpoint)
    {
        if (folderIds.Count == 0)
        {
            return;
        }

        var wanted = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (int id in folderIds)
        {
            wanted[CorpusFolderIds.StandInName(id)] = id;
        }

        dynamic store = storeObject;
        dynamic? root = null;
        dynamic? children = null;
        try
        {
            try
            {
                root = store.GetRootFolder();
                children = root!.Folders;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return;
            }

            int count = TryReadStruct(() => (int)children!.Count) ?? 0;
            for (int i = 1; i <= count && checkpoint.Step("scan stand-in"); i++)
            {
                dynamic? child = null;
                try
                {
                    child = children![i];
                    string? name = TryRead<string>(() => (string)child!.Name);
                    string? entryId = TryRead<string>(() => (string)child!.EntryID);
                    if (name == null || entryId == null || walkedFolderIds.Contains(entryId)
                        || !wanted.TryGetValue(name, out int folderId))
                    {
                        continue;
                    }

                    CollectCorpusItems(child!, folderId, corpusId, rows, ref legacyTagged, checkpoint);
                    walkedFolderIds.Add(entryId);
                    createdFolders.Add(new CorpusManifestFolder(entryId, name, folderId));
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    // A child that cannot be opened is skipped; the scan does not report it.
                }
                finally
                {
                    Release(child);
                }
            }
        }
        finally
        {
            Release(children);
            Release(root);
        }
    }

    /// <summary>
    /// Adds every item of one folder whose subject parses as this corpus's, and counts those with the legacy
    /// corpus tag. A <c>GetTable</c> LIKE prefilter narrows the walk: its fragment holds no brackets and is in
    /// every subject of either kind. The ordinal parse of the row's own subject decides. Returns why the walk
    /// ended early, or null when it read the folder to its end.
    /// </summary>
    private static string? CollectCorpusItems(
        object folderObject,
        int folderId,
        string corpusId,
        List<ScanRow> rows,
        ref int legacyTagged,
        ComStaCheckpoint checkpoint)
    {
        dynamic folder = folderObject;
        dynamic? table = null;
        int legacyHere = 0;
        try
        {
            table = folder.GetTable(
                "@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + CorpusPlan.DaslCountFragment + "%'");

            // A step per row, because walking a store of tens of thousands of items takes minutes. Every row is
            // a safe point: the walk only reads, and when it is stopped it returns what it has.
            while (!(bool)table.EndOfTable && checkpoint.Step("scan row"))
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    object[] values = (object[])row.GetValues();
                    string? entryId = values.Length > 0 ? values[0] as string : null;
                    string? subject = values.Length > 1 ? values[1] as string : null;
                    CorpusSubjectKind kind = CorpusPlan.ClassifySubject(subject, corpusId, out int ordinal);
                    if (entryId != null && kind == CorpusSubjectKind.Current)
                    {
                        rows.Add(new ScanRow(ordinal, entryId, folderId));
                    }
                    else if (kind == CorpusSubjectKind.Legacy)
                    {
                        legacyHere++;
                    }
                }
                finally
                {
                    Release(row);
                }
            }

            return null;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return ToolFailure.Describe(ex);
        }
        finally
        {
            // Added when the walk failed halfway too: a partial count still tells the caller that there are
            // such items.
            legacyTagged += legacyHere;
            Release(table);
        }
    }
}
