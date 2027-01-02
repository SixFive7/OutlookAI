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

    /// <summary>What one read-only scan of a store found.</summary>
    /// <param name="Items">Items whose subject parses as the current corpus's.</param>
    /// <param name="Unread">The folders it could not read, each with the reason: what lies there is not in the items.</param>
    public sealed record ScanResult(IReadOnlyList<ScanRow> Items, IReadOnlyList<string> Unread)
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
    /// Read-only: every item in the store whose subject parses as belonging to <paramref name="corpusId"/>.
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

    /// <summary>
    /// The scan itself. Whatever it could not read is in <see cref="ScanResult.Unread"/>: a folder, the list of folders below
    /// one, or one of those. Only what Outlook says is not there is left out without a word.
    /// </summary>
    public static ScanResult ScanStore(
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
        var unread = new List<string>();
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
                // default folder the store lacks, and a scan may create nothing. A folder that is absent or
                // invisible is skipped here; its stand-in is walked below, by name.
                OutlookComSession.DefaultFolderResolution resolution;
                try
                {
                    folder = ResolveVisibleDefaultFolder((object)store, folderId, out resolution, out _);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    unread.Add(UnreadFolder(folderId, ToolFailure.Describe(ex)));
                    continue;
                }

                if (folder == null)
                {
                    if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
                    {
                        unread.Add(UnreadFolder(folderId, NoSuchAnswer));
                    }

                    continue;
                }

                CollectCorpusItems(folder!, folderId, corpusId, rows, unread, checkpoint);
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
        CollectStandIns((object)store, scanIds, corpusId, rows, createdFolders, walkedFolderIds, unread, checkpoint);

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
                folder = OpenRecordedFolder((object)store, created, out bool renamed);

                // Under the id of the folder the stand-in replaces: a census compares where an item is with
                // where the plan puts it, and a Junk Email item in the Junk Email stand-in is where it belongs.
                // A folder with another name is none of the plan's, so what it holds is misplaced.
                CollectCorpusItems(folder!, renamed ? 0 : created.FolderId, corpusId, rows, unread, checkpoint);
                walkedFolderIds.Add(created.EntryId);
                createdFolders.Add(created);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                if (!SaysItIsGone(ex))
                {
                    unread.Add("the folder recorded as '" + created.Name + "' - " + ToolFailure.Describe(ex));
                }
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
                store, corpusId, population, rows, createdFolders, walkedFolderIds, unread, checkpoint);
        }

        return new ScanResult(rows, unread.Distinct(StringComparer.Ordinal).ToList()) { Folders = createdFolders };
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
        ICollection<string> unread,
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
            string where = parentId == null ? "the root" : (standIn ? "the stand-in for " : string.Empty) + CorpusPlan.DefaultFolderLabel(parentId.Value);
            dynamic? parent = null;
            try
            {
                if (parentId == null)
                {
                    parent = store.GetRootFolder();
                }
                else if (!standIn)
                {
                    // One the store cannot name is unread already: the scan asked for it as a folder of its own.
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

                if (parent != null)
                {
                    CollectChildren(
                        (object)parent!,
                        where,
                        name => name.Contains(CorpusManifest.CreatedFolderPrefix, StringComparison.Ordinal)
                            ? CorpusFolderIds.ForCreatedFolder(parentId, name, population)
                            : null,
                        corpusId, rows, createdFolders, walkedFolderIds, unread, checkpoint);
                }
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                unread.Add(where + " - " + ToolFailure.Describe(ex));
            }
            finally
            {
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
        ICollection<string> unread,
        ComStaCheckpoint checkpoint)
    {
        Dictionary<string, int> wanted = folderIds.ToDictionary(CorpusFolderIds.StandInName, StringComparer.Ordinal);
        dynamic store = storeObject;
        object? root = null;
        try
        {
            root = store.GetRootFolder();
            CollectChildren(
                root!, "the root", name => wanted.TryGetValue(name, out int id) ? id : null,
                corpusId, rows, createdFolders, walkedFolderIds, unread, checkpoint);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            unread.Add("the root - " + ToolFailure.Describe(ex));
        }
        finally
        {
            Release(root);
        }
    }

    /// <summary>
    /// Collects the corpus items of each folder directly below <paramref name="parentObject"/> that
    /// <paramref name="folderIdOf"/> takes by its name, under the folder id it gives, and reports the folder. One that was
    /// walked already is passed over, and one that does not read is unread.
    /// </summary>
    private static void CollectChildren(
        object parentObject,
        string where,
        Func<string, int?> folderIdOf,
        string corpusId,
        List<ScanRow> rows,
        List<CorpusManifestFolder> createdFolders,
        HashSet<string> walkedFolderIds,
        ICollection<string> unread,
        ComStaCheckpoint checkpoint)
    {
        dynamic? children = null;
        try
        {
            children = ((dynamic)parentObject).Folders;
            int count = (int)children!.Count;
            for (int i = 1; i <= count && checkpoint.Step("scan folder below " + where); i++)
            {
                dynamic? child = null;
                try
                {
                    child = children![i];
                    string name = (string)child!.Name;
                    string entryId = (string)child!.EntryID;
                    if (walkedFolderIds.Contains(entryId) || folderIdOf(name) is not int folderId)
                    {
                        continue;
                    }

                    CollectCorpusItems(child!, folderId, corpusId, rows, unread, checkpoint);
                    walkedFolderIds.Add(entryId);
                    createdFolders.Add(new CorpusManifestFolder(entryId, name, folderId));
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    unread.Add("folder " + i + " below " + where + " - " + ToolFailure.Describe(ex));
                }
                finally
                {
                    Release(child);
                }
            }
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            unread.Add("the folders below " + where + " - " + ToolFailure.Describe(ex));
        }
        finally
        {
            Release(children);
        }
    }

    /// <summary>
    /// A folder the manifest records, opened by its id in this store. <paramref name="renamed"/> when it has another name now:
    /// then it is no longer the folder the plan means, whatever its id says.
    /// </summary>
    private static dynamic OpenRecordedFolder(object storeObject, CorpusManifestFolder recorded, out bool renamed)
    {
        dynamic store = storeObject;
        dynamic folder = store.Session.GetFolderFromID(recorded.EntryId, (string)store.StoreID);
        renamed = !string.Equals((string)folder.Name, recorded.Name, StringComparison.Ordinal);
        return folder;
    }

    private const string NoSuchAnswer = "the store could not say which folder it is";

    private static string UnreadFolder(int folderId, string why) => CorpusPlan.DefaultFolderLabel(folderId) + " - " + why;

    /// <summary>
    /// Adds every item of one folder whose subject parses as this corpus's. A <c>GetTable</c> LIKE prefilter
    /// narrows the walk: its fragment holds no brackets and is in every subject. The ordinal parse of the row's
    /// own subject decides. A walk that ended early adds its folder to <paramref name="unread"/>.
    /// </summary>
    private static void CollectCorpusItems(
        dynamic folder,
        int folderId,
        string corpusId,
        List<ScanRow> rows,
        ICollection<string> unread,
        ComStaCheckpoint checkpoint)
    {
        dynamic? table = null;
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
                    if (entryId != null && CorpusPlan.TryParseOrdinal(subject, corpusId, out int ordinal))
                    {
                        rows.Add(new ScanRow(ordinal, entryId, folderId));
                    }
                }
                finally
                {
                    Release(row);
                }
            }
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            unread.Add(UnreadFolder(folderId, ToolFailure.Describe(ex)));
        }
        finally
        {
            Release(table);
        }
    }
}
