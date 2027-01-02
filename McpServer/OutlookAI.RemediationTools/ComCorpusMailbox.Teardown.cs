// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// Taking away: the one delete by the two-key rule, a teardown, and the purge of probe items.
public static partial class ComCorpusMailbox
{
    /// <summary>
    /// How many purge passes a probe makes over the store. Two, because <c>MailItem.Delete()</c> is a soft
    /// delete: the first pass moves a probe item into Deleted Items, where it gets a new EntryID, and the
    /// second pass scans again, finds that id and deletes the item for good.
    /// </summary>
    private const int ProbeResiduePasses = 2;

    /// <summary>How many passes a teardown makes before it reports what is left.</summary>
    private const int TeardownMaxPasses = 6;

    /// <summary>What a teardown did.</summary>
    /// <param name="Considered">Items examined.</param>
    /// <param name="Deleted">Items deleted.</param>
    /// <param name="RefusedByRule">Items the two-key rule declined to delete.</param>
    /// <param name="AlreadyGone">Manifest entries whose item no longer exists.</param>
    /// <param name="Failed">Deletes that threw.</param>
    /// <param name="FoldersMoved">Builder-created folders it deleted, which in a data file moves them to Deleted Items.</param>
    /// <param name="RemainingInStore">Corpus items a final read-only scan still found.</param>
    /// <param name="LegacyTagged">
    /// Items found with <see cref="CorpusPlan.LegacySubjectTag"/>. When there is one, the teardown
    /// attempted nothing: every delete would be refused one by one and look like a rule failure.
    /// </param>
    public sealed record TeardownOutcome(
        int Considered,
        int Deleted,
        int RefusedByRule,
        int AlreadyGone,
        int Failed,
        int FoldersMoved,
        int RemainingInStore,
        int LegacyTagged);

    /// <summary>
    /// Whether one scanned row is a throwaway probe item: its subject parsed to
    /// <see cref="CorpusPlan.ProbeOrdinal"/>, the reserved ordinal every probe subject carries and no plan
    /// produces.
    /// <para>
    /// This is the whole selection rule of the residue purge. It is a pure function over a
    /// <see cref="ScanRow"/>, because what decides which items a delete addresses has to be testable without a
    /// mailbox.
    /// </para>
    /// </summary>
    public static bool IsProbeResidue(ScanRow row)
    {
        ArgumentNullException.ThrowIfNull(row);
        return row.Ordinal == CorpusPlan.ProbeOrdinal;
    }

    /// <summary>
    /// The probe rows out of a scan, in scan order. It touches no store.
    /// <para>
    /// The EntryID allowlist is built from the result, so this is one of the two keys
    /// <see cref="CorpusSafety.MayDelete"/> requires. The other is its own ordinal tag match against the
    /// subject as it reads at delete time.
    /// </para>
    /// </summary>
    public static IReadOnlyList<ScanRow> SelectProbeResidue(IEnumerable<ScanRow> rows)
    {
        ArgumentNullException.ThrowIfNull(rows);
        return rows.Where(IsProbeResidue).ToList();
    }

    /// <summary>
    /// Deletes every probe item in the store, and returns how many it deleted.
    /// <para>
    /// Each probe rung creates one throwaway item and deletes it in a <c>finally</c>. <c>MailItem.Delete()</c>
    /// is a soft delete, so the item then sits in Deleted Items under an EntryID no manifest records. The
    /// census after a build reports such an item as a fault, and the build then fails.
    /// </para>
    /// <para>
    /// It runs at the start of a pass as well as after each item. The run at the start removes what an earlier
    /// run stranded: one that was killed, one whose STA thread did not acknowledge its stop (see
    /// <see cref="ComStaRunner"/>), or one that threw between the save and the reading of the EntryID.
    /// </para>
    /// <para>
    /// Both keys are required, as in a teardown. The EntryID allowlist comes from this enumeration alone - a
    /// fresh <see cref="ScanStore"/>, filtered by <see cref="IsProbeResidue"/> - and <see cref="DeleteOne"/>
    /// reads each subject again and applies <see cref="CorpusSafety.MayDelete"/> before it deletes.
    /// </para>
    /// <para>
    /// Each pass walks the corpus-tagged rows of every folder once, and the first pass that finds no residue is
    /// the last.
    /// </para>
    /// </summary>
    private static int PurgeProbeResidue(
        dynamic store, dynamic ns, string storeId, string corpusId, ComStaCheckpoint checkpoint,
        IReadOnlyList<int>? extraFolderIds = null)
    {
        // No manifest: with one, the scan would also walk the builder-created folders it records. A probe item
        // is made in the Inbox or in Drafts and soft-deleted into Deleted Items, all three in ScanFolderIds.
        // The undated probe makes its items in the Calendar, Contacts and Tasks, or in the stand-in for one the
        // store lacks: it passes those folder ids in, and the scan walks each folder and its stand-in.
        CorpusManifest? noManifest = null;
        int deleted = 0;
        for (int pass = 0; pass < ProbeResiduePasses; pass++)
        {
            if (!checkpoint.Step("purge pass"))
            {
                break;
            }

            ScanResult scan = ScanStore(
                store, noManifest, corpusId, checkpoint, population: null, walkCreatedFolders: false, extraFolderIds: extraFolderIds);
            IReadOnlyList<ScanRow> residue = SelectProbeResidue(scan.Items);
            if (residue.Count == 0)
            {
                break;
            }

            HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(residue.Select(r => r.EntryId));
            foreach (ScanRow row in checkpoint.Steps(residue, "purge delete"))
            {
                if (DeleteOne(ns, storeId, row.EntryId, allowlist, corpusId) == DeleteVerdict.Deleted)
                {
                    deleted++;
                }
            }
        }

        return deleted;
    }

    /// <summary>
    /// The folders <see cref="SweepProbeResidueOutsideTarget"/> reads in every store but the target: Drafts,
    /// where the default store files an unsent item's first save, whichever store's folder created it, and
    /// Deleted Items, where deleting one puts it. Deleted Items comes last, as in every scan here.
    /// </summary>
    public static IReadOnlyList<int> CrossStoreResidueFolderIds { get; } = new[] { DraftsFolderId, CorpusPlan.DeletedItemsFolderId };

    /// <summary>What the cross-store residue sweep found in one store that is not the target.</summary>
    /// <param name="Store">The store's display name.</param>
    /// <param name="Found">Probe items of this corpus it found there.</param>
    /// <param name="Deleted">How many of them it deleted, by the two-key rule.</param>
    /// <param name="Unread">What it could not read there, each with the reason.</param>
    public sealed record ResidueSweep(string Store, int Found, int Deleted, IReadOnlyList<string> Unread);

    /// <summary>
    /// Removes this corpus's probe items from every store of the profile except the target. Returns one line
    /// for each store it found anything in or could not read whole.
    /// <para>
    /// Outlook files a new unsent item's first save in the Drafts of the profile's default store, whichever
    /// store's folder created it. A probe rung that fails between that save and its move leaves its item there,
    /// outside the target and outside what <see cref="PurgeProbeResidue"/> reads. The probes run no rung that
    /// files through another store, and each deletes its item where it landed; this sweep is the safety net
    /// behind them.
    /// </para>
    /// <para>
    /// It writes outside the target store, so its scope is narrow. It reads each store's Drafts and Deleted
    /// Items, found without creating either, and selects only items whose subject parses as this corpus's
    /// reserved probe ordinal (<see cref="IsProbeResidue"/>). <see cref="DeleteOne"/> deletes each by the
    /// two-key rule against the ids this scan found. Corpus items, and anything that is not a probe item, are
    /// never touched.
    /// </para>
    /// </summary>
    public static IReadOnlyList<ResidueSweep> SweepProbeResidueOutsideTarget(string storeDisplayName, string corpusId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        return WithOutlook<IReadOnlyList<ResidueSweep>>(
            "corpus cross-store residue sweep",
            TimeSpan.FromMinutes(10),
            (ns, stores, checkpoint) =>
            {
                var results = new List<ResidueSweep>();
                // A store that will not open stops the sweep: it cannot say that the residue there is gone.
                foreach (StoreSlot slot in StoreWalker.Walk((object)stores))
                {
                    if (!checkpoint.Step("residue sweep store"))
                    {
                        break;
                    }

                    if (!slot.Opened)
                    {
                        throw new InvalidOperationException(
                            "Store " + slot.Position + " of the profile would not open (" + slot.OpenFailure
                            + "), so its probe residue cannot be swept.");
                    }

                    dynamic other = slot.Store!;
                    string? name = TryRead<string>(() => (string)other!.DisplayName);
                    string? otherId = TryRead<string>(() => (string)other!.StoreID);
                    if (string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (name == null || otherId == null)
                    {
                        results.Add(new ResidueSweep(
                            name ?? "store " + slot.Position.ToString(CultureInfo.InvariantCulture) + " of the profile",
                            0,
                            0,
                            new[] { name == null ? "its name could not be read" : "its id could not be read" }));
                        continue;
                    }

                    int found = 0;
                    int deleted = 0;
                    var unread = new SortedSet<string>(StringComparer.Ordinal);
                    for (int pass = 0; pass < ProbeResiduePasses; pass++)
                    {
                        var rows = new List<ScanRow>();
                        int legacy = 0;
                        foreach (int folderId in CrossStoreResidueFolderIds)
                        {
                            dynamic? folder = null;
                            try
                            {
                                folder = ResolveVisibleDefaultFolder(
                                    (object)other!, folderId, out OutlookComSession.DefaultFolderResolution resolution, out _);
                                if (folder != null)
                                {
                                    string? failure = CollectCorpusItems((object)folder!, folderId, corpusId, rows, ref legacy, checkpoint);
                                    if (failure != null)
                                    {
                                        unread.Add(NameOfSweptFolder(folderId) + " - " + failure);
                                    }
                                }
                                else if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
                                {
                                    unread.Add(NameOfSweptFolder(folderId) + " - the store could not say which folder it is");
                                }
                            }
                            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                            {
                                unread.Add(NameOfSweptFolder(folderId) + " - " + ToolFailure.Describe(ex));
                            }
                            finally
                            {
                                Release(folder);
                            }
                        }

                        IReadOnlyList<ScanRow> residue = SelectProbeResidue(rows);
                        if (residue.Count == 0)
                        {
                            break;
                        }

                        if (pass == 0)
                        {
                            found = residue.Count;
                        }

                        HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(residue.Select(r => r.EntryId));
                        foreach (ScanRow row in checkpoint.Steps(residue, "residue sweep delete"))
                        {
                            if (DeleteOne(ns!, otherId, row.EntryId, allowlist, corpusId) == DeleteVerdict.Deleted && pass == 0)
                            {
                                deleted++;
                            }
                        }
                    }

                    if (found > 0 || unread.Count > 0)
                    {
                        results.Add(new ResidueSweep(name, found, deleted, unread.ToArray()));
                    }
                }

                return (IReadOnlyList<ResidueSweep>)results;
            });
    }

    private static string NameOfSweptFolder(int folderId) => folderId == DraftsFolderId ? "Drafts" : "Deleted Items";

    /// <summary>
    /// Removes what the manifest records, and then what those removals turned into.
    /// <para>
    /// <c>MailItem.Delete()</c> on an item in any folder but Deleted Items is a soft delete: the item moves to
    /// Deleted Items and gets a new EntryID, which no manifest holds. So the second phase reads the store,
    /// collects the current EntryIDs of the items whose subject parses as this corpus's, and uses that set as
    /// the allowlist of another delete pass - again by the two-key rule, and in this one store. It repeats
    /// until a scan comes back empty or <see cref="TeardownMaxPasses"/> passes are done.
    /// </para>
    /// </summary>
    public static TeardownOutcome Teardown(
        string storeDisplayName, string corpusId, CorpusManifest manifest, CorpusPopulation? population = null)
    {
        // The population decides only which folders the scans below walk: a population's undated items live in
        // the Calendar, Contacts and Tasks, which the scan for a measurement corpus does not read.
        ArgumentNullException.ThrowIfNull(manifest);
        HashSet<string> manifestIds = CorpusSafety.BuildEntryIdAllowlist(manifest.EntryIds);

        return WithCorpusStore<TeardownOutcome>(
            "corpus teardown",
            null,
            storeDisplayName,
            "the corpus teardown",
            (ns, store, checkpoint) =>
            {
                int considered = 0;
                int deleted = 0;
                int refused = 0;
                int gone = 0;
                int failed = 0;
                int foldersMoved = 0;
                int remaining;
                string storeId = (string)store.StoreID;

                // First: refuse a corpus this tool cannot address. An item with the legacy tag fails the
                // subject half of the two-key rule, so going on would refuse every id of the manifest one by
                // one, as if the ids were wrong.
                ScanResult preflight = ScanStore(store!, manifest, corpusId, checkpoint, population);
                if (preflight.LegacyTagged > 0)
                {
                    return new TeardownOutcome(
                        0, 0, 0, 0, 0, 0, preflight.Items.Count, preflight.LegacyTagged);
                }

                // Phase 1: the ids in the manifest. Each id is addressed on its own, so stopping between two
                // deletes leaves the rest where the manifest says they are.
                foreach (string entryId in checkpoint.Steps(manifestIds, "teardown delete"))
                {
                    considered++;
                    DeleteVerdict verdict = DeleteOne(ns!, storeId, entryId, manifestIds, corpusId);
                    switch (verdict)
                    {
                        case DeleteVerdict.Deleted: deleted++; break;
                        case DeleteVerdict.Refused: refused++; break;
                        case DeleteVerdict.Gone: gone++; break;
                        default: failed++; break;
                    }
                }

                // Phase 2: what those deletes turned into, and items whose manifest line was lost.
                for (int pass = 0; pass < TeardownMaxPasses; pass++)
                {
                    if (!checkpoint.Step("teardown pass"))
                    {
                        break;
                    }

                    IReadOnlyList<ScanRow> found = ScanStore(store!, manifest, corpusId, checkpoint, population).Items;
                    if (found.Count == 0)
                    {
                        break;
                    }

                    HashSet<string> passIds = CorpusSafety.BuildEntryIdAllowlist(found.Select(r => r.EntryId));
                    foreach (string entryId in checkpoint.Steps(passIds, "teardown delete"))
                    {
                        considered++;
                        DeleteVerdict verdict = DeleteOne(ns!, storeId, entryId, passIds, corpusId);
                        switch (verdict)
                        {
                            case DeleteVerdict.Deleted: deleted++; break;
                            case DeleteVerdict.Refused: refused++; break;
                            case DeleteVerdict.Gone: gone++; break;
                            default: failed++; break;
                        }
                    }
                }

                foldersMoved = RemoveCreatedFolders(ns!, storeId, manifest, checkpoint);
                remaining = ScanStore(store!, manifest, corpusId, checkpoint, population).Items.Count;

                return new TeardownOutcome(
                    considered, deleted, refused, gone, failed, foldersMoved, remaining, 0);
            });
    }

    private enum DeleteVerdict
    {
        Deleted,
        Refused,
        Gone,
        Failed,
    }

    private static DeleteVerdict DeleteOne(dynamic ns, string storeId, string entryId, ISet<string> allowlist, string corpusId)
    {
        dynamic? item = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return DeleteVerdict.Gone;
            }

            string? subject = TryRead<string>(() => (string)item!.Subject);

            // The two-key rule, against the subject as it reads right now, not as the manifest recorded it.
            if (!CorpusSafety.MayDelete(entryId, subject, allowlist, corpusId))
            {
                return DeleteVerdict.Refused;
            }

            item!.Delete();
            return DeleteVerdict.Deleted;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return DeleteVerdict.Failed;
        }
        finally
        {
            Release(item);
        }
    }

    /// <summary>
    /// Removes the folders the builder created, and only when both keys agree: the folder's EntryID is one the
    /// manifest records creating, and its name contains <see cref="CorpusManifest.CreatedFolderPrefix"/>.
    /// </summary>
    private static int RemoveCreatedFolders(
        dynamic ns, string storeId, CorpusManifest manifest, ComStaCheckpoint checkpoint)
    {
        int moved = 0;
        foreach (CorpusManifestFolder record in checkpoint.Steps(manifest.Folders, "remove created folder"))
        {
            dynamic? folder = null;
            try
            {
                folder = ns.GetFolderFromID(record.EntryId, storeId);
                string name = (string)folder!.Name;
                if (!name.Contains(CorpusManifest.CreatedFolderPrefix, StringComparison.Ordinal))
                {
                    continue;
                }

                if ((int)folder.Items.Count != 0)
                {
                    continue; // still holds something - leave it and let the count report it
                }

                folder.Delete();
                moved++;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                // Already gone, or Outlook refused the delete. Either way it is not counted.
            }
            finally
            {
                Release(folder);
            }
        }

        return moved;
    }
}
