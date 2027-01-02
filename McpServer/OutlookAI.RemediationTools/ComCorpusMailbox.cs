// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

/// <summary>
/// The COM half of the corpus generator, and the only half that touches a mailbox. Every decision - which store
/// is acceptable, what item N looks like, which items may be deleted, whether the dates it wrote are real - is
/// made by the pure types beside it (<see cref="CorpusSafety"/>, <see cref="CorpusPlan"/>,
/// <see cref="CorpusDateFidelity"/>, <see cref="CorpusManifest"/>), which T1 tests without Outlook. This class
/// opens, creates, saves, reads back, deletes and releases.
/// <para>
/// It runs on one STA thread, releases every COM reference, selects with a <c>GetTable</c> LIKE prefilter and
/// an ordinal re-check, and writes to items addressed by EntryID. A build of tens of thousands of items runs in
/// one STA session with its folders resolved once: a session per item would spend more time starting Outlook
/// objects than writing mail.
/// </para>
/// <para>
/// Every loop steps through a <see cref="ComStaCheckpoint"/>. .NET cannot stop a thread safely from outside, so
/// a loop that does not step cannot be stopped, and would go on creating and deleting items after its caller
/// was told the run had failed. <see cref="ComStaRunner"/> says what the caller is told when a stop is not
/// acknowledged.
/// </para>
/// </summary>
public static class ComCorpusMailbox
{
    /// <summary>PR_MESSAGE_DELIVERY_TIME - what MailItem.ReceivedTime and urn:schemas:httpmail:datereceived read.</summary>
    private const string PrMessageDeliveryTime = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";

    /// <summary>PR_CLIENT_SUBMIT_TIME - what MailItem.SentOn and urn:schemas:httpmail:date read.</summary>
    private const string PrClientSubmitTime = "http://schemas.microsoft.com/mapi/proptag/0x00390040";

    /// <summary>PR_MESSAGE_FLAGS - MSGFLAG_READ 0x1, MSGFLAG_UNSENT 0x8.</summary>
    private const string PrMessageFlags = "http://schemas.microsoft.com/mapi/proptag/0x0E070003";

    private const int MsgFlagRead = 0x1;

    /// <summary>MSGFLAG_SUBMIT - "this message is queued for delivery". The bit that puts an item in the Outbox.</summary>
    private const int MsgFlagSubmit = 0x4;

    private const int MsgFlagUnsent = 0x8;

    // The sender and conversation properties a population writes, all through the PropertyAccessor: the object
    // model has no setter for any of them. Both the sender and the sent-representing half are written, because
    // each reader - Outlook's From, the index's System.Message.FromAddress - chooses which one it shows.
    private const string PrSenderName = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F";
    private const string PrSenderAddrType = "http://schemas.microsoft.com/mapi/proptag/0x0C1E001F";
    private const string PrSenderEmailAddress = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F";
    private const string PrSenderSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
    private const string PrSentRepresentingName = "http://schemas.microsoft.com/mapi/proptag/0x0042001F";
    private const string PrSentRepresentingAddrType = "http://schemas.microsoft.com/mapi/proptag/0x0064001F";
    private const string PrSentRepresentingEmailAddress = "http://schemas.microsoft.com/mapi/proptag/0x0065001F";
    private const string PrSentRepresentingSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F";
    private const string PrConversationTopic = "http://schemas.microsoft.com/mapi/proptag/0x0070001F";
    private const string PrConversationIndex = "http://schemas.microsoft.com/mapi/proptag/0x00710102";

    /// <summary>Default-folder ids whose direct children a scan looks through for created folders.</summary>
    private static readonly int[] CreatedFolderParentIds = { 6, 5 };

    /// <summary>Default-folder id for Junk Email; a PST often has no such default folder.</summary>
    private const int JunkFolderId = 23;

    /// <summary>Default-folder id for Drafts - where Outlook files an unsent item whatever folder it was added to.</summary>
    private const int DraftsFolderId = 16;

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

    /// <summary>How many rows a probe's verification table may walk before giving up.</summary>
    private const int ProbeTableRowCap = 2_000;

    /// <summary>
    /// How many purge passes a probe makes over the store. Two, because <c>MailItem.Delete()</c> is a soft
    /// delete: the first pass moves a probe item into Deleted Items, where it gets a new EntryID, and the
    /// second pass scans again, finds that id and deletes the item for good.
    /// </summary>
    private const int ProbeResiduePasses = 2;

    /// <summary>How many passes a teardown makes before it reports what is left.</summary>
    private const int TeardownMaxPasses = 6;

    /// <summary>Progress during a build. Elapsed comes from a Stopwatch, never the wall clock.</summary>
    /// <param name="Created">Items created so far.</param>
    /// <param name="Skipped">Ordinals already present in the manifest.</param>
    /// <param name="Failed">Items whose creation threw.</param>
    /// <param name="Remaining">Ordinals still to do.</param>
    /// <param name="BodyBytesWritten">Sum of body lengths written so far.</param>
    /// <param name="Elapsed">Monotonic elapsed time since the build started.</param>
    public sealed record BuildProgress(int Created, int Skipped, int Failed, int Remaining, long BodyBytesWritten, TimeSpan Elapsed);

    /// <summary>What a build did.</summary>
    /// <param name="Created">Items created.</param>
    /// <param name="Skipped">Ordinals already present.</param>
    /// <param name="Failed">Items whose creation threw.</param>
    /// <param name="BodyBytesWritten">Sum of body lengths written.</param>
    /// <param name="Elapsed">Monotonic elapsed time.</param>
    /// <param name="FirstError">The first failure's message, so a run that failed everywhere says why once.</param>
    public sealed record BuildOutcome(int Created, int Skipped, int Failed, long BodyBytesWritten, TimeSpan Elapsed, string? FirstError);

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
    public sealed record ResidueSweep(string Store, int Found, int Deleted);

    /// <summary>
    /// Removes this corpus's probe items from every store of the profile except the target. Returns one line
    /// for each store it found anything in.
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
                    if (name == null || otherId == null
                        || string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    int found = 0;
                    int deleted = 0;
                    for (int pass = 0; pass < ProbeResiduePasses; pass++)
                    {
                        var rows = new List<ScanRow>();
                        int legacy = 0;
                        foreach (int folderId in CrossStoreResidueFolderIds)
                        {
                            dynamic? folder = null;
                            try
                            {
                                folder = ResolveVisibleDefaultFolder((object)other!, folderId, out _, out _);
                                if (folder != null)
                                {
                                    CollectCorpusItems(folder!, folderId, corpusId, rows, ref legacy, checkpoint);
                                }
                            }
                            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                            {
                                // A folder that will not open is skipped; its probe items are not found.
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

                    if (found > 0)
                    {
                        results.Add(new ResidueSweep(name, found, deleted));
                    }
                }


                return (IReadOnlyList<ResidueSweep>)results;
            });
    }

    /// <summary>
    /// Reads the four facts <see cref="CorpusSafety.EvaluateStore"/> judges a store on. Read-only. Each fact is
    /// read in its own try block, so one that will not read leaves the others intact and the verdict is
    /// "unprovable" instead of an exception.
    /// </summary>
    public static CorpusStoreFacts ReadStoreFacts(string storeDisplayName)
    {
        return WithCorpusStore<CorpusStoreFacts>(
            "corpus store facts",
            TimeSpan.FromMinutes(3),
            storeDisplayName,
            null,
            (ns, store, checkpoint) =>
            {
                if (store == null)
                {
                    return new CorpusStoreFacts(null, null, null, null);
                }

                return new CorpusStoreFacts(
                    TryRead<string>(() => (string)store!.DisplayName),
                    TryReadStruct(() => (bool)store!.IsDataFileStore),
                    TryReadStruct(() => (int)store!.ExchangeStoreType),
                    TryRead<string>(() => (string)store!.FilePath));
            });
    }

    /// <summary>
    /// Reads what <see cref="CorpusSafety.EvaluateProfile"/> judges the profile on: how many accounts exist,
    /// and how many of them deliver into the target store.
    /// <para>
    /// Delivery stores are compared by <c>StoreID</c>, never by display name: a person can change names and a
    /// profile may hold two stores with the same one, so a name comparison could clear an account that does
    /// deliver into the target.
    /// </para>
    /// <para>
    /// An account whose <c>DeliveryStore</c> cannot be read is counted, not skipped: "no account delivers here"
    /// has to cover every account to prove anything.
    /// </para>
    /// </summary>
    public static CorpusProfileFacts ReadProfileFacts(string storeDisplayName)
    {
        return WithCorpusStore<CorpusProfileFacts>(
            "corpus profile facts",
            TimeSpan.FromMinutes(3),
            storeDisplayName,
            null,
            (ns, store, checkpoint) =>
            {
                dynamic? accounts = null;
                try
                {
                    string? targetStoreId = store == null ? null : TryRead<string>(() => (string)store!.StoreID);

                    accounts = ns.Accounts;
                    int? count = TryReadStruct(() => (int)accounts!.Count);
                    if (count == null)
                    {
                        return new CorpusProfileFacts(null, 0, 0, checkpoint.ProfileName);
                    }

                    int delivering = 0;
                    int unreadable = 0;
                    for (int i = 1; i <= count.Value; i++)
                    {
                        if (!checkpoint.Step("profile account"))
                        {
                            break;
                        }

                        dynamic? account = null;
                        dynamic? deliveryStore = null;
                        try
                        {
                            account = accounts![i];
                            deliveryStore = account!.DeliveryStore;
                            string? deliveryStoreId = deliveryStore == null
                                ? null
                                : TryRead<string>(() => (string)deliveryStore!.StoreID);
                            if (deliveryStoreId == null || targetStoreId == null)
                            {
                                unreadable++;
                            }
                            else if (string.Equals(deliveryStoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
                            {
                                delivering++;
                            }
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            unreadable++;
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }

                    return new CorpusProfileFacts(count, delivering, unreadable, checkpoint.ProfileName);
                }
                finally
                {
                    Release(accounts);
                }
            });
    }

    /// <summary>
    /// Walks the store's ladder (<see cref="CorpusPlacement.LadderFor"/>) against its Inbox, one throwaway item
    /// per rung, and reports where each one ended up: its store first, then its folder and its folder's table.
    /// Every probe item is deleted before this returns, by the two-key rule and in whichever store it landed,
    /// and then purged from Deleted Items by <see cref="PurgeProbeResidue"/>. The purge also runs once before
    /// the first rung, for what an earlier run left.
    /// <para>
    /// The Inbox is the folder to probe, because the plan puts most of the items there - but only a visible
    /// one, found without a creating lookup. In a store that has none, such as a PST attached with
    /// <c>AddStoreEx</c>, <c>GetDefaultFolder(olFolderInbox)</c> hands back the PST's invisible root; such a
    /// store is probed in the stand-in the build will adopt.
    /// </para>
    /// <para>
    /// A store that is not the profile's default is probed with
    /// <see cref="CorpusPlacement.NonDefaultStoreLadder"/> alone: every other rung files its item in the
    /// default store's Drafts on the first save, so probing it would itself write outside the target.
    /// </para>
    /// </summary>
    public static CorpusPlacementSurvey ProbePlacement(string storeDisplayName, string corpusId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        return WithCorpusStore<CorpusPlacementSurvey>(
            "corpus placement probe",
            TimeSpan.FromMinutes(10),
            storeDisplayName,
            "the placement probe",
            (ns, store, checkpoint) =>
            {
                dynamic? target = null;
                dynamic? drafts = null;
                var probes = new List<CorpusPlacementProbe>();
                try
                {
                    string storeId = (string)store.StoreID;
                    bool isDefault = IsDefaultStore(ns!, storeId);
                    target = ResolveTargetFolder((object)store, 6, create: true, out bool standIn, out _)
                        ?? throw new InvalidOperationException(
                            "The store cannot say whether it has an Inbox - the folder mask would not read - so there is no "
                            + "folder the placement probe can safely target.");
                    bool targetVisible = IsVisibleFolder((object)store, (object)target!);
                    drafts = isDefault ? ResolveVisibleDefaultFolder((object)store, DraftsFolderId, out _, out _) : null;
                    string targetName = TryRead<string>(() => (string)target!.Name) ?? string.Empty;
                    string targetFolderId = (string)target!.EntryID;

                    // Before the first rung: what an earlier run left in the store.
                    PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);

                    // The safe point is between rungs. A rung creates one throwaway item and deletes it in its
                    // own finally; stopping inside one would leave an item no manifest records.
                    foreach (CorpusPlacementMethod method in checkpoint.Steps(CorpusPlacement.LadderFor(isDefault), "placement rung"))
                    {
                        if (CorpusPlacement.CreatesInDrafts(method) && drafts == null)
                        {
                            probes.Add(new CorpusPlacementProbe(
                                method, targetName, false, false, false, null,
                                "the store has no visible Drafts folder to create the item in", true, false, targetVisible));
                            continue;
                        }

                        probes.Add(RunOnePlacementProbe(
                            ns!, target!, drafts, storeId, targetFolderId, targetName, corpusId, method, checkpoint, targetVisible));

                        // After each rung too: its own delete was a soft one, so the item is in Deleted Items
                        // under a new id.
                        PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);
                    }

                    return new CorpusPlacementSurvey(isDefault, targetName, standIn, probes);
                }
                finally
                {
                    Release(drafts);
                    Release(target);
                }
            });
    }

    private static CorpusPlacementProbe RunOnePlacementProbe(
        dynamic ns,
        dynamic target,
        dynamic? drafts,
        string storeId,
        string targetFolderId,
        string targetFolderName,
        string corpusId,
        CorpusPlacementMethod method,
        ComStaCheckpoint checkpoint,
        bool targetVisible)
    {
        dynamic? items = null;
        dynamic? mail = null;
        string? entryId = null;
        string deleteFrom = storeId;
        try
        {
            dynamic source = CorpusPlacement.CreatesInDrafts(method) ? drafts! : target;
            items = source.Items;

            // CommitNewItem hands out the item's id as soon as the item is saved, and it is read again after
            // the move below. ApplyMessageFlags and Move can both throw, and the finally cannot delete an item
            // whose id nothing holds.
            //
            // It also says in which store the item was saved, because Outlook files a new unsent item's first
            // save in the default store's Drafts, whichever store's folder created it. A save outside the
            // target is a write no allowlist named, so the rung is unusable, and the finally deletes the item
            // in the store it is in.
            mail = CommitNewItem(
                (object)ns, (object)items!, method, ProbeSubject(corpusId, "placement " + method), "placement probe",
                isRead: true, compose: null, storeId, out entryId, out string? savedStoreId);
            if (savedStoreId != null && !string.Equals(savedStoreId, storeId, StringComparison.OrdinalIgnoreCase))
            {
                deleteFrom = savedStoreId;
                return new CorpusPlacementProbe(
                    method, targetFolderName, false, false, false, null,
                    "its first save landed in another store", true, WroteOutsideTargetStore: true, TargetVisible: targetVisible);
            }

            ApplyMessageFlags(mail!, isRead: true, clearUnsent: CorpusPlacement.WritesSentFlag(method));

            if (CorpusPlacement.RequiresMove(method))
            {
                // A move issues a new EntryID: everything after this point, the delete in the finally included,
                // has to use the moved item's id.
                dynamic moved = mail!.Move(target);
                Release(mail);
                mail = moved;
            }

            // Read again for every rung, because after a move the earlier id names nothing. When this throws,
            // the finally holds the earlier id, and the purge at the start of the next pass finds the item
            // either way.
            entryId = (string)mail!.EntryID;
            bool sentFlag = TryReadStruct(() => (bool)mail!.Sent) ?? false;
            Release(mail);
            mail = null;

            // Opened again by EntryID: the question is where the store put it, not what the handle it was
            // written through says.
            string? parentId = null;
            string? parentName = null;
            dynamic? reopened = null;
            try
            {
                reopened = ns.GetItemFromID(entryId, storeId);
                dynamic? parent = null;
                try
                {
                    parent = reopened!.Parent;
                    parentId = TryRead<string>(() => (string)parent!.EntryID);
                    parentName = TryRead<string>(() => (string)parent!.Name);
                }
                finally
                {
                    Release(parent);
                }
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusPlacementProbe(
                    method, targetFolderName, false, false, sentFlag, null, ex.Message, true, false, targetVisible);
            }
            finally
            {
                Release(reopened);
            }

            bool parentMatches = parentId != null
                && string.Equals(parentId, targetFolderId, StringComparison.OrdinalIgnoreCase);

            // This decides the rung. The freshness sweep enumerates a folder through its table, so an item the
            // table does not carry is missing from the measurement, whatever its Parent says.
            TableLookup lookup = TableFind(target, ProbeSubjectFilter(corpusId), entryId!, checkpoint);

            return new CorpusPlacementProbe(
                method,
                targetFolderName,
                parentMatches,
                lookup == TableLookup.Found,
                sentFlag,
                parentName,
                null,
                lookup != TableLookup.Inconclusive,
                false,
                targetVisible);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusPlacementProbe(
                method, targetFolderName, false, false, false, null, ex.Message, true, false, targetVisible);
        }
        finally
        {
            Release(mail);
            Release(items);
            if (entryId != null)
            {
                DeleteOne(ns, deleteFrom, entryId, CorpusSafety.BuildEntryIdAllowlist(new[] { entryId }), corpusId);
            }
        }
    }

    /// <summary>
    /// Whether the store is the profile's default store - the one an unsent item's first save lands in.
    /// </summary>
    private static bool IsDefaultStore(dynamic ns, string storeId)
    {
        dynamic? defaultStore = null;
        try
        {
            defaultStore = TryRead<object>(() => (object)ns.DefaultStore);
            string? defaultId = defaultStore == null ? null : TryRead<string>(() => (string)((dynamic)defaultStore).StoreID);
            return defaultId != null && string.Equals(defaultId, storeId, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            Release(defaultStore);
        }
    }

    /// <summary>
    /// Makes every write a population build makes - two recipient rows, one attachment, the sender and a
    /// conversation index - on one throwaway item, places it the way the build will, opens it again by EntryID
    /// and reads each of them back. Deletes the item by the two-key rule and purges what the soft delete
    /// leaves, like the placement probe.
    /// <para>
    /// Outlook can decline a write without an error, and the item then only looks built. This finds that out on
    /// one throwaway item.
    /// </para>
    /// </summary>
    public static CorpusEnrichmentProbe ProbeEnrichment(
        string storeDisplayName, string corpusId, CorpusPlacementMethod placement)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        CorpusCorrespondent from = CorpusPopulation.Correspondents[0];

        // Addressed to the store's owner, like every received item of a population: an owner whose name is an
        // address is the one recipient Outlook can refuse to resolve (CorpusCorrespondent.ToRecipientSpec).
        CorpusMailboxOwner owner = CorpusMailboxOwner.ForStore(storeDisplayName);
        CorpusCorrespondent to = new(owner.Name, owner.Address);
        CorpusCorrespondent cc = CorpusPopulation.Correspondents[2];
        var planned = new CorpusItemEnrichment(
            from,
            new[] { new CorpusRecipient(to, CorpusRecipientKind.To), new CorpusRecipient(cc, CorpusRecipientKind.Cc) },
            new[] { new CorpusAttachment("notes-probe.txt", CorpusAttachmentKind.Text, CorpusAttachmentContent.Text("gasket valve piston")) },
            threadKey: 0,
            conversationTopic: "enrichment probe",
            conversationIndex: ProbeConversationIndex());

        return WithCorpusStore<CorpusEnrichmentProbe>(
            "corpus enrichment probe",
            TimeSpan.FromMinutes(10),
            storeDisplayName,
            "the enrichment probe",
            (ns, store, checkpoint) =>
            {
                dynamic? target = null;
                dynamic? drafts = null;
                dynamic? items = null;
                dynamic? mail = null;
                string? entryId = null;
                string? deleteFrom = null;
                string directory = NewAttachmentDirectory(corpusId);
                List<string> files = new();
                try
                {
                    string storeId = (string)store.StoreID;
                    deleteFrom = storeId;
                    target = ResolveTargetFolder((object)store, 6, create: true, out _, out _)
                        ?? throw new InvalidOperationException("The store cannot say whether it has an Inbox; nothing to probe in.");
                    drafts = CorpusPlacement.CreatesInDrafts(placement)
                        ? ResolveVisibleDefaultFolder((object)store, DraftsFolderId, out _, out _)
                            ?? throw new InvalidOperationException("The placement rung creates in Drafts and the store has no visible Drafts folder.")
                        : null;
                    PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);

                    items = (CorpusPlacement.CreatesInDrafts(placement) ? drafts : target)!.Items;
                    mail = CommitNewItem(
                        (object)ns!, (object)items!, placement, ProbeSubject(corpusId, "enrichment"), "enrichment probe",
                        isRead: true,
                        compose: m =>
                        {
                            AddRecipients(m, planned);
                            files = AddAttachments(m, planned, directory);
                        },
                        storeId, out entryId, out string? savedStoreId);
                    if (savedStoreId != null && !string.Equals(savedStoreId, storeId, StringComparison.OrdinalIgnoreCase))
                    {
                        deleteFrom = savedStoreId;
                        return new CorpusEnrichmentProbe(false, false, false, false, null,
                            "the probe item's first save landed in another store - a write no allowlist named");
                    }

                    ApplyEnrichmentProperties(mail, planned);
                    ApplyMessageFlags(mail, isRead: true, clearUnsent: CorpusPlacement.WritesSentFlag(placement));
                    if (CorpusPlacement.RequiresMove(placement))
                    {
                        dynamic moved = mail.Move(target);
                        Release(mail);
                        mail = moved;
                    }

                    entryId = (string)mail!.EntryID;
                    Release(mail);
                    mail = null;

                    CorpusEnrichmentObservation seen = ReadOneEnrichment(ns!, storeId, entryId!, 0);
                    if (seen.Error != null)
                    {
                        return new CorpusEnrichmentProbe(false, false, false, false, null, seen.Error);
                    }

                    bool sender = string.Equals(seen.SenderAddress, from.Address, StringComparison.OrdinalIgnoreCase);
                    bool recipients = seen.Recipients != null
                        && seen.Recipients.Count == 2
                        && seen.Recipients.Any(r => string.Equals(r.Address, to.Address, StringComparison.OrdinalIgnoreCase) && r.Kind == 1)
                        && seen.Recipients.Any(r => string.Equals(r.Address, cc.Address, StringComparison.OrdinalIgnoreCase) && r.Kind == 2);
                    bool attachment = seen.AttachmentNames != null
                        && seen.AttachmentNames.Count == 1
                        && string.Equals(seen.AttachmentNames[0], "notes-probe.txt", StringComparison.OrdinalIgnoreCase);
                    bool index = string.Equals(seen.ConversationIndexHex, planned.ConversationIndexHex, StringComparison.OrdinalIgnoreCase);
                    return new CorpusEnrichmentProbe(sender, recipients, attachment, index, seen.ConversationId, null);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    return new CorpusEnrichmentProbe(false, false, false, false, null, ex.Message);
                }
                finally
                {
                    Release(mail);
                    Release(items);
                    DeleteQuietly(files);
                    DeleteDirectoryQuietly(directory);
                    if (store != null && ns != null)
                    {
                        string? storeId = TryRead<string>(() => (string)store!.StoreID);
                        if (entryId != null && (deleteFrom ?? storeId) != null)
                        {
                            DeleteOne(ns, (deleteFrom ?? storeId)!, entryId, CorpusSafety.BuildEntryIdAllowlist(new[] { entryId }), corpusId);
                        }
                        if (storeId != null)
                        {
                            PurgeProbeResidue(store, ns, storeId, corpusId, checkpoint);
                        }
                    }
                    Release(drafts);
                    Release(target);
                }
            });
    }

    /// <summary>
    /// Read-only: opens every item the manifest records and reads back what a population wrote - sender,
    /// recipients, attachment names, conversation index and the conversation id the store computed from it; for
    /// an undated item its message class and its delivery time. <see cref="CorpusEnrichmentCheck.Compare"/>
    /// judges the result.
    /// </summary>
    public static IReadOnlyList<CorpusEnrichmentObservation> ReadEnrichment(
        string storeDisplayName, CorpusManifest manifest, CorpusPlan plan)
    {
        ArgumentNullException.ThrowIfNull(manifest);
        ArgumentNullException.ThrowIfNull(plan);
        return WithCorpusStore<IReadOnlyList<CorpusEnrichmentObservation>>(
            "corpus enrichment read-back",
            null,
            storeDisplayName,
            "the enrichment read-back",
            (ns, store, checkpoint) =>
            {
                var observations = new List<CorpusEnrichmentObservation>();
                string storeId = (string)store.StoreID;
                foreach (CorpusManifestItem item in checkpoint.Steps(
                    manifest.Items.Values.OrderBy(i => i.Ordinal).ToList(), "enrichment read-back"))
                {
                    // A contact has no Recipients and a task no SenderEmailAddress, so the mail read-back would
                    // record each of them as a failed read. An undated item is read for what it is judged on.
                    bool undated = item.Ordinal >= 1 && item.Ordinal <= (plan.FixedItemCount ?? 0)
                        && plan.Describe(item.Ordinal).IsUndated;
                    observations.Add(undated
                        ? ReadOneUndated(ns!, storeId, item.EntryId, item.Ordinal)
                        : ReadOneEnrichment(ns!, storeId, item.EntryId, item.Ordinal));
                }

                return (IReadOnlyList<CorpusEnrichmentObservation>)observations;
            });
    }

    private static CorpusEnrichmentObservation ReadOneEnrichment(dynamic ns, string storeId, string entryId, int ordinal)
    {
        dynamic? item = null;
        dynamic? recipients = null;
        dynamic? attachments = null;
        dynamic? accessor = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
            }

            string? senderAddress = TryRead<string>(() => (string)item!.SenderEmailAddress);
            string? senderName = TryRead<string>(() => (string)item!.SenderName);

            List<CorpusObservedRecipient>? rows = null;
            recipients = TryRead<object>(() => (object)item!.Recipients);
            if (recipients != null)
            {
                rows = new List<CorpusObservedRecipient>();
                int count = TryReadStruct(() => (int)recipients!.Count) ?? 0;
                for (int i = 1; i <= count; i++)
                {
                    dynamic? recipient = null;
                    try
                    {
                        recipient = recipients![i];
                        rows.Add(new CorpusObservedRecipient(
                            TryRead<string>(() => (string)recipient!.Address),
                            TryReadStruct(() => (int)recipient!.Type) ?? 0));
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }
            }

            List<string>? names = null;
            attachments = TryRead<object>(() => (object)item!.Attachments);
            if (attachments != null)
            {
                names = new List<string>();
                int count = TryReadStruct(() => (int)attachments!.Count) ?? 0;
                for (int i = 1; i <= count; i++)
                {
                    dynamic? attachment = null;
                    try
                    {
                        attachment = attachments![i];
                        names.Add(TryRead<string>(() => (string)attachment!.FileName) ?? string.Empty);
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }

            string? indexHex = null;
            accessor = TryRead<object>(() => (object)item!.PropertyAccessor);
            if (accessor != null)
            {
                object? raw = TryRead<object>(() => (object)accessor!.GetProperty(PrConversationIndex));
                if (raw is byte[] bytes)
                {
                    indexHex = Hex.Upper(bytes);
                }
            }

            string? conversationId = TryRead<string>(() => (string)item!.ConversationID);
            return new CorpusEnrichmentObservation(ordinal, senderAddress, senderName, rows, names, indexHex, conversationId);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
        }
        finally
        {
            Release(accessor);
            Release(attachments);
            Release(recipients);
            Release(item);
        }
    }

    /// <summary>
    /// Creates one undated item of <paramref name="spec"/>'s kind in the folder whose Items collection is
    /// <paramref name="items"/>, saves it, and returns its EntryID, the StoreID of the store the save put it in
    /// - the caller compares that with the target - and why the delivery time could not be removed, or null.
    /// The build and the undated probe both call it, so the probe proves the write path the build uses.
    /// <para>
    /// It writes no received date, moves nothing, adds no recipient and sends nothing. An appointment gets no
    /// attendees, so it is never a meeting request, and no reminder; a task no due date and no reminder; a
    /// contact no e-mail address.
    /// </para>
    /// <para>
    /// A refused removal is returned, not thrown: the item is saved by then, and the caller needs its EntryID
    /// to delete or record it.
    /// </para>
    /// <para>
    /// <paramref name="removeDeliveryTime"/> false skips the removal, for an item that has to be undated in the
    /// index and not in the store (<see cref="CorpusUndatedCriterion.IndexDatesAsPlanned"/>). A PST refuses the
    /// removal for every kind, and the index does not use a contact's delivery time (both seen on Office LTSC
    /// 2024).
    /// </para>
    /// <para>
    /// A <see cref="CorpusUndatedDetail.DeliveryUtc"/> - an all-kinds appointment or task has one - is written
    /// after the first save through the PropertyAccessor, as <see cref="ApplyDates"/> dates a mail item, saved,
    /// and read back. The caller records the read-back, or the refusal, before it judges it.
    /// </para>
    /// </summary>
    private static (string EntryId, string? SavedStoreId, string? RemovalRefused, DateTime? DeliveryReadBackUtc, string? DeliveryRefused) CreateUndatedItem(
        dynamic items, CorpusItemSpec spec, string body, CorpusUndatedDetail detail, bool removeDeliveryTime = true)
    {
        dynamic? item = null;
        try
        {
            item = items.Add(CorpusItemKinds.OlItemTypeOf(spec.Kind));
            switch (spec.Kind)
            {
                case CorpusItemKind.Appointment:
                    item!.Subject = spec.Subject;
                    item.Body = body;
                    item.ReminderSet = false;
                    DateTime start = DateTime.SpecifyKind(detail.AppointmentStartUtc!.Value, DateTimeKind.Utc);
                    item.StartUTC = start;
                    item.EndUTC = start.AddMinutes(detail.AppointmentMinutes!.Value);
                    break;
                case CorpusItemKind.Contact:
                    // The name first, the subject after it. Both carry the tag, whichever of the two Outlook
                    // keeps as PR_SUBJECT.
                    item!.FullName = detail.ContactFullName;
                    item.Subject = spec.Subject;
                    item.Body = body;
                    break;
                case CorpusItemKind.Task:
                    item!.Subject = spec.Subject;
                    item.Body = body;
                    item.ReminderSet = false;
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(spec), "Only an undated kind is created here.");
            }

            item.Save();

            // Read as soon as it exists, so every path below can hand it back for deletion.
            string entryId = (string)item!.EntryID;

            // A PST gives an appointment, a contact and a task PR_MESSAGE_DELIVERY_TIME at this first save, and
            // refuses to remove it through the PropertyAccessor (UnauthorizedAccessException; both seen on
            // Office LTSC 2024). So a refusal is returned, for the probe and the build to report.
            string? removalRefused = removeDeliveryTime ? TryRemoveDeliveryTime((object)item!) : null;
            DateTime? deliveryReadBack = null;
            string? deliveryRefused = null;
            if (detail.DeliveryUtc is DateTime planned)
            {
                (deliveryReadBack, deliveryRefused) = WritePlannedDeliveryTime((object)item!, planned);
            }

            return (TryRead<string>(() => (string)item!.EntryID) ?? entryId, SavedItemStoreId(item), removalRefused,
                deliveryReadBack, deliveryRefused);
        }
        finally
        {
            Release(item);
        }
    }

    /// <summary>
    /// Writes <paramref name="deliveryUtc"/> as PR_MESSAGE_DELIVERY_TIME on a saved appointment or task of an
    /// all-kinds population, saves it, and reads the property back. It goes through the PropertyAccessor, in
    /// UTC, as <see cref="ApplyDates"/> dates a mail item. A refusal is returned as its description, never
    /// thrown: the item is saved by then, and the caller needs its EntryID to record or delete it.
    /// </summary>
    private static (DateTime? ReadBackUtc, string? Refused) WritePlannedDeliveryTime(dynamic item, DateTime deliveryUtc)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            accessor!.SetProperty(PrMessageDeliveryTime, DateTime.SpecifyKind(deliveryUtc, DateTimeKind.Utc));
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return (null, ToolFailure.Describe(ex));
        }
        finally
        {
            Release(accessor);
        }

        try
        {
            item.Save();
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return (null, ToolFailure.Describe(ex));
        }

        return (ReadDeliveryTime(item), null);
    }

    /// <summary>
    /// PR_MESSAGE_DELIVERY_TIME as the PropertyAccessor reads it - in UTC, as it writes it - or null when it is
    /// absent or would not read. Callers only compare it with a planned instant, so the two need no telling
    /// apart.
    /// </summary>
    private static DateTime? ReadDeliveryTime(dynamic item)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            object? value = accessor!.GetProperty(PrMessageDeliveryTime);
            return value is DateTime d ? DateTime.SpecifyKind(d, DateTimeKind.Utc) : null;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return null;
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>
    /// <see cref="RemoveDeliveryTime"/>, with a refusal returned as its description instead of thrown. Null
    /// when the property is gone or was never there.
    /// </summary>
    private static string? TryRemoveDeliveryTime(dynamic item)
    {
        try
        {
            RemoveDeliveryTime(item);
            return null;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return ToolFailure.Describe(ex);
        }
    }

    /// <summary>
    /// Removes PR_MESSAGE_DELIVERY_TIME from a saved undated item and saves it again. An item that does not
    /// carry the property is left alone and not saved twice. Any other failure goes to
    /// <see cref="TryRemoveDeliveryTime"/>, which reports it, so the build refuses to file an item the index
    /// would date.
    /// </summary>
    private static void RemoveDeliveryTime(dynamic item)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            try
            {
                accessor!.DeleteProperty(PrMessageDeliveryTime);
            }
            catch (COMException ex) when (IsPropertyNotFound(ex))
            {
                return;
            }
        }
        finally
        {
            Release(accessor);
        }

        item.Save();
    }

    /// <summary>
    /// Whether <paramref name="item"/> carries PR_MESSAGE_DELIVERY_TIME: true when it can be read, false when
    /// the store says it does not exist (MAPI_E_NOT_FOUND), and null for any other failure. A failed read is
    /// never reported as "absent", because "absent" is the answer an undated item is built to give.
    /// </summary>
    private static bool? ReadDeliveryTimePresence(dynamic item)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            _ = accessor!.GetProperty(PrMessageDeliveryTime);
            return true;
        }
        catch (COMException ex) when (IsPropertyNotFound(ex))
        {
            return false;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return null;
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>MAPI_E_NOT_FOUND, the PropertyAccessor's "no such property on this item".</summary>
    private static bool IsPropertyNotFound(COMException ex)
        => ex.HResult == unchecked((int)0x8004010F);

    /// <summary>
    /// For each of <paramref name="kinds"/>: creates one throwaway undated item where the build will file
    /// that kind - its default folder, found visible without a creating lookup, or the stand-in
    /// <see cref="ResolveTargetFolder"/> makes and the build then adopts - with
    /// <see cref="CreateUndatedItem"/>, the build's own write path. It checks that the save stayed in the
    /// target store, opens the item again by EntryID and reads back its folder, its subject tag, its
    /// message class and its delivery time. It deletes the item by the two-key rule, in whichever store it
    /// landed, and purges what the soft delete leaves from Deleted Items and from the kind's own folder. A
    /// store that cannot say whether it has the folder is reported unreachable, which refuses the build.
    /// </summary>
    /// <param name="removeDeliveryTime">
    /// Whether to remove the delivery time after the first save, as the build will. False for a population
    /// whose undated items have to be undated in the index
    /// (<see cref="CorpusUndatedCriterion.IndexDatesAsPlanned"/>).
    /// </param>
    /// <param name="plannedDeliveryUtc">
    /// For an all-kinds population: the delivery time the probe writes on its appointment and its task, as
    /// the build writes each one's planned instant, and then reads back - so a store that will not take it
    /// refuses the build before an item is made. Null, the default, writes none.
    /// </param>
    public static IReadOnlyList<CorpusUndatedProbe> ProbeUndated(
        string storeDisplayName,
        string corpusId,
        IReadOnlyList<CorpusItemKind> kinds,
        bool removeDeliveryTime = true,
        DateTime? plannedDeliveryUtc = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        ArgumentNullException.ThrowIfNull(kinds);
        return WithCorpusStore<IReadOnlyList<CorpusUndatedProbe>>(
            "corpus undated probe",
            TimeSpan.FromMinutes(10),
            storeDisplayName,
            "the undated probe",
            (ns, store, checkpoint) =>
            {
                var probes = new List<CorpusUndatedProbe>();
                string storeId = (string)store.StoreID;
                int[] folderIds = kinds.Select(CorpusItemKinds.FolderIdOf).ToArray();
                PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint, folderIds);

                foreach (CorpusItemKind kind in checkpoint.Steps(kinds, "undated probe"))
                {
                    probes.Add(RunOneUndatedProbe(
                        store!, ns!, storeId, corpusId, kind, checkpoint, removeDeliveryTime,
                        kind is CorpusItemKind.Appointment or CorpusItemKind.Task ? plannedDeliveryUtc : null));
                    PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint, folderIds);
                }

                return (IReadOnlyList<CorpusUndatedProbe>)probes;
            });
    }

    private static CorpusUndatedProbe RunOneUndatedProbe(
        dynamic store,
        dynamic ns,
        string storeId,
        string corpusId,
        CorpusItemKind kind,
        ComStaCheckpoint checkpoint,
        bool removeDeliveryTime,
        DateTime? plannedDeliveryUtc)
    {
        int folderId = CorpusItemKinds.FolderIdOf(kind);
        dynamic? folder = null;
        dynamic? items = null;
        dynamic? item = null;
        dynamic? parent = null;
        string? entryId = null;
        string deleteFrom = storeId;
        try
        {
            string? folderEntryId;
            try
            {
                // Where the build will file this kind: the visible default folder, or else the stand-in the
                // build adopts.
                folder = ResolveTargetFolder((object)store, folderId, create: true, out _, out _);
                if (folder == null)
                {
                    return new CorpusUndatedProbe(kind, false, false, false, false, false, true,
                        "cannot tell whether the store has this kind's default folder - its designation would not read");
                }

                items = folder!.Items;
                folderEntryId = (string)folder.EntryID;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusUndatedProbe(kind, false, false, false, false, false, true, ex.Message);
            }

            string subject = ProbeSubject(corpusId, "undated " + kind.ToString().ToLowerInvariant());
            var spec = new CorpusItemSpec(
                CorpusPlan.ProbeOrdinal, folderId, subject, 13, CorpusItemSpec.UndatedInstant, CorpusItemSpec.UndatedInstant,
                true, "probe", "undated-probe", kind);
            var detail = new CorpusUndatedDetail(
                kind,
                kind == CorpusItemKind.Appointment ? new DateTime(2026, 1, 1, 9, 0, 0, DateTimeKind.Utc) : null,
                kind == CorpusItemKind.Appointment ? 30 : null,
                kind == CorpusItemKind.Contact ? subject : null,
                plannedDeliveryUtc);
            // The cast to object keeps the call, and so its tuple, statically typed.
            (string createdId, string? savedStoreId, string? removalRefused, DateTime? deliveryReadBack, string? deliveryRefused) =
                CreateUndatedItem((object)items!, spec, "undated probe", detail, removeDeliveryTime);
            entryId = createdId;
            if (savedStoreId != null && !string.Equals(savedStoreId, storeId, StringComparison.OrdinalIgnoreCase))
            {
                // Saved into another store: the finally deletes it there, and the kind is refused.
                deleteFrom = savedStoreId;
                return new CorpusUndatedProbe(kind, true, false, false, false, false, false, null, removalRefused)
                {
                    PlannedDeliveryUtc = plannedDeliveryUtc,
                    DeliveryReadBackUtc = deliveryReadBack,
                    DeliveryWriteRefused = deliveryRefused,
                };
            }

            item = ns.GetItemFromID(entryId, storeId);
            parent = TryRead<object>(() => (object)item!.Parent);
            string? parentId = parent == null ? null : TryRead<string>(() => (string)parent!.EntryID);
            bool inFolder = parentId != null && string.Equals(parentId, folderEntryId, StringComparison.OrdinalIgnoreCase);
            string? readSubject = TryRead<string>(() => (string)item!.Subject);
            bool tagParses = CorpusPlan.TryParseOrdinal(readSubject, corpusId, out int parsed) && parsed == CorpusPlan.ProbeOrdinal;
            bool? dated = ReadDeliveryTimePresence(item!);
            string? messageClass = TryRead<string>(() => (string)item!.MessageClass);
            bool classMatches = CorpusMessageFlags.ClassMatches(messageClass, CorpusItemKinds.MessageClassOf(kind));

            // A second reading of the received date, by the store: the folder's own table, restricted on it.
            // The casts to object keep the lookups typed.
            bool? tableUndated = CorpusUndatedTable.Verdict(
                Answer(TableFind((object)folder!, CorpusUndatedTable.Filter(corpusId, withReceivedDate: false), entryId, checkpoint)),
                Answer(TableFind((object)folder!, CorpusUndatedTable.Filter(corpusId, withReceivedDate: true), entryId, checkpoint)));
            return new CorpusUndatedProbe(
                kind, true, inFolder, tagParses, dated == false, classMatches, true, null, removalRefused, tableUndated)
            {
                PlannedDeliveryUtc = plannedDeliveryUtc,
                // Read on the item as opened again: what the store holds, not what the handle that wrote it
                // says.
                DeliveryReadBackUtc = plannedDeliveryUtc == null ? deliveryReadBack : ReadDeliveryTime(item!),
                DeliveryWriteRefused = deliveryRefused,
            };
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusUndatedProbe(kind, folder != null, false, false, false, false, true, ToolFailure.Describe(ex));
        }
        finally
        {
            Release(parent);
            Release(item);
            Release(items);
            Release(folder);
            if (entryId != null)
            {
                DeleteOne(ns, deleteFrom, entryId, CorpusSafety.BuildEntryIdAllowlist(new[] { entryId }), corpusId);
            }
        }
    }

    /// <summary>
    /// Read-only: what an undated item carries - its message class and its delivery time.
    /// <see cref="CorpusEnrichmentCheck.Compare"/> judges an undated ordinal on them.
    /// </summary>
    private static CorpusEnrichmentObservation ReadOneUndated(dynamic ns, string storeId, string entryId, int ordinal)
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
                return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
            }

            string? messageClass = TryRead<string>(() => (string)item!.MessageClass);
            bool? dated = ReadDeliveryTimePresence(item!);
            return new CorpusEnrichmentObservation(
                ordinal, null, null, null, null, null, null, null, messageClass, dated)
            {
                DeliveryUtc = dated == true ? ReadDeliveryTime(item!) : null,
            };
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
        }
        finally
        {
            Release(item);
        }
    }

    /// <summary>A fixed, valid 22-byte conversation header for the probe: 0x01, a FILETIME, a GUID.</summary>
    private static byte[] ProbeConversationIndex()
    {
        var bytes = new List<byte> { 0x01 };
        long high = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc).ToFileTimeUtc() >> 24;
        for (int shift = 32; shift >= 0; shift -= 8)
        {
            bytes.Add((byte)((high >> shift) & 0xFF));
        }

        bytes.AddRange(new Guid("6f75746c-6f6f-6b61-692d-70726f626521").ToByteArray());
        return bytes.ToArray();
    }

    /// <summary>
    /// A DASL LIKE restriction without brackets that selects the probe items alone: the corpus tag and the
    /// reserved probe ordinal.
    /// <para>
    /// It names the probe ordinal because a walk over the whole corpus reaches <see cref="ProbeTableRowCap"/>
    /// in a large folder before it reaches the probe item.
    /// </para>
    /// </summary>
    private static string ProbeSubjectFilter(string corpusId)
        => "@SQL=" + "\"" + "urn:schemas:httpmail:subject" + "\"" + " LIKE '%"
            + CorpusPlan.DaslSubjectFragment(corpusId, CorpusPlan.ProbeOrdinal) + "%'";

    /// <summary>
    /// The subject every throwaway probe item carries: both tags and the reserved probe ordinal. So a probe is
    /// deletable by the same two-key rule as a corpus item, is found by the same scan when this process dies
    /// between creating one and deleting it, and can be selected alone by <see cref="ProbeSubjectFilter"/>.
    /// </summary>
    private static string ProbeSubject(string corpusId, string what)
        => CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + corpusId + "#"
            + CorpusPlan.ProbeOrdinal.ToString("D7", System.Globalization.CultureInfo.InvariantCulture) + "] " + what;

    /// <summary>
    /// Writes the read state, and clears MSGFLAG_UNSENT when the placement rung asks for it, so the store does
    /// not file the item as a draft. MSGFLAG_SUBMIT is always cleared: it means "queued for delivery", and an
    /// item that keeps it can end up in the Outbox.
    /// <para>
    /// The new value is derived from the flags the item already has. Writing a whole value would destroy
    /// MSGFLAG_HASATTACH, MSGFLAG_FROMME and whatever else the store set.
    /// </para>
    /// <para>
    /// This is the only place that writes the read state. <c>MailItem.UnRead</c> is the object model's view of
    /// the same MSGFLAG_READ bit.
    /// </para>
    /// <para>
    /// MSGFLAG_UNSENT decides which folder the item lives in, so a rung that serves as a control keeps it. The
    /// read bit does not move an item, and it is written whichever rung places the item, because an unread-only
    /// filter needs unread items to select.
    /// </para>
    /// </summary>
    private static void ApplyMessageFlags(dynamic mail, bool isRead, bool clearUnsent)
    {
        dynamic? accessor = null;
        try
        {
            accessor = mail.PropertyAccessor;
            int current = TryReadStruct(() => (int)accessor!.GetProperty(PrMessageFlags)) ?? MsgFlagUnsent;
            int wanted = current & ~MsgFlagSubmit;
            if (clearUnsent)
            {
                wanted &= ~MsgFlagUnsent;
            }

            wanted = isRead ? (wanted | MsgFlagRead) : (wanted & ~MsgFlagRead);
            if (wanted != current)
            {
                accessor.SetProperty(PrMessageFlags, wanted);
            }
        }
        finally
        {
            Release(accessor);
        }

        mail.Save();
    }

    /// <summary>
    /// Walks <see cref="CorpusDateFidelity.Ladder"/> against the store's Inbox, one throwaway item per rung,
    /// and reports what each rung achieved. Every probe item is deleted before this returns, by the two-key
    /// rule, and purged from Deleted Items by <see cref="PurgeProbeResidue"/> - before the first rung and after
    /// each item.
    /// <para>
    /// A rung that reads back displaced by exactly the machine's UTC offset is tried once more with a value
    /// corrected for it, and the second try is what is reported. The caller sees only whether the corrected
    /// write landed, not the PropertyAccessor's conversion to local time.
    /// </para>
    /// </summary>
    public static IReadOnlyList<CorpusDateProbe> ProbeDateFidelity(
        string storeDisplayName, string corpusId, DateTime requestedUtc, CorpusPlacementMethod placement)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        DateTime requested = DateTime.SpecifyKind(requestedUtc, DateTimeKind.Utc);
        TimeSpan localOffset = TimeZoneInfo.Local.GetUtcOffset(requested);

        return WithCorpusStore<IReadOnlyList<CorpusDateProbe>>(
            "corpus date fidelity probe",
            TimeSpan.FromMinutes(10),
            storeDisplayName,
            "the date probe",
            (ns, store, checkpoint) =>
            {
                dynamic? folder = null;
                dynamic? drafts = null;
                var probes = new List<CorpusDateProbe>();
                try
                {
                    string storeId = (string)store.StoreID;

                    // The folder the placement probe targeted: the store's visible Inbox, or its stand-in. A
                    // PST attached with AddStoreEx has no Inbox, and GetDefaultFolder hands back its invisible
                    // root.
                    folder = ResolveTargetFolder((object)store, 6, create: true, out _, out _)
                        ?? throw new InvalidOperationException("The store cannot say whether it has an Inbox; nothing to probe in.");
                    drafts = CorpusPlacement.CreatesInDrafts(placement)
                        ? ResolveVisibleDefaultFolder((object)store, DraftsFolderId, out _, out _)
                            ?? throw new InvalidOperationException("The placement rung creates in Drafts and the store has no visible Drafts folder.")
                        : null;

                    // As in the placement probe: once before the first rung, and once after each throwaway
                    // item, whose own delete moved it into Deleted Items under a new id.
                    PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);

                    foreach (CorpusDateWriteMethod method in checkpoint.Steps(CorpusDateFidelity.Ladder, "date rung"))
                    {
                        CorpusDateProbe first = RunOneProbe(
                            ns!, folder!, drafts, storeId, corpusId, method, placement, requested, requested,
                            checkpoint);
                        PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);
                        CorpusDateOffsetVerdict verdict =
                            CorpusDateFidelity.ClassifyOffset(requested, first.ReadBackReceivedUtc, localOffset);
                        if (verdict != CorpusDateOffsetVerdict.LocalOffsetApplied)
                        {
                            probes.Add(first);
                            continue;
                        }

                        DateTime compensated = CorpusDateFidelity.CompensatedWriteValue(
                            requested, verdict, localOffset, first.ReadBackReceivedUtc!.Value);
                        probes.Add(RunOneProbe(
                            ns!, folder!, drafts, storeId, corpusId, method, placement, requested, compensated,
                            checkpoint));
                        PurgeProbeResidue(store!, ns!, storeId, corpusId, checkpoint);
                    }

                    return (IReadOnlyList<CorpusDateProbe>)probes;
                }
                finally
                {
                    Release(drafts);
                    Release(folder);
                }
            });
    }

    /// <summary>
    /// Creates the missing items of <paramref name="plan"/> up to <paramref name="itemCount"/>, in one STA
    /// session. <paramref name="record"/> is called with each created item before the next one is started,
    /// so an interrupted build leaves a manifest that describes everything it made, except at most one item.
    /// </summary>
    /// <param name="plan">The corpus shape.</param>
    /// <param name="storeDisplayName">Target store; already vetted by <see cref="CorpusSafety.EvaluateStore"/>.</param>
    /// <param name="itemCount">Build ordinals 1..itemCount, skipping those the manifest already holds.</param>
    /// <param name="dateMethod">The date-write rung the probe verified.</param>
    /// <param name="placement">The placement rung the probe verified - what makes items live where the plan says.</param>
    /// <param name="writeShift">Correction added to every date written; <see cref="TimeSpan.Zero"/> unless the probe found an offset.</param>
    /// <param name="manifest">What already exists; also receives created folders.</param>
    /// <param name="record">Called with every created item; must persist it before returning.</param>
    /// <param name="recordFolder">Called with every folder the builder had to create.</param>
    /// <param name="progress">Called every <paramref name="progressEvery"/> items.</param>
    /// <param name="progressEvery">Progress interval in items.</param>
    public static BuildOutcome Build(
        CorpusPlan plan,
        string storeDisplayName,
        int itemCount,
        CorpusDateWriteMethod dateMethod,
        CorpusPlacementMethod placement,
        TimeSpan writeShift,
        CorpusManifest manifest,
        Action<CorpusManifestItem> record,
        Action<CorpusManifestFolder> recordFolder,
        Action<BuildProgress> progress,
        int progressEvery)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(manifest);
        ArgumentNullException.ThrowIfNull(record);
        ArgumentNullException.ThrowIfNull(recordFolder);
        ArgumentNullException.ThrowIfNull(progress);

        List<int> todo = manifest.MissingOrdinals(itemCount).ToList();
        int skipped = itemCount - todo.Count;

        // Monotonic: this is reported as build throughput and compared between runs.
        Stopwatch elapsed = Stopwatch.StartNew();

        return WithCorpusStore<BuildOutcome>(
            "corpus build",
            null,
            storeDisplayName,
            "the corpus build",
            (ns, store, checkpoint) =>
            {
                var folderItems = new Dictionary<int, dynamic>();
                var folders = new Dictionary<int, dynamic>();
                dynamic? draftsItems = null;
                string? attachmentDirectory = null;
                int created = 0;
                int failed = 0;
                long bytes = 0;
                string? firstError = null;
                try
                {
                    // Read before the first item is created: nothing may be written into a store that cannot
                    // answer this. Every item's first save is checked against it, and a save that Outlook files
                    // in another store - a write no allowlist named - stops the build.
                    string targetStoreId = (string)store.StoreID;

                    if (CorpusPlacement.CreatesInDrafts(placement))
                    {
                        dynamic draftsFolder = ResolveFolder(store!, DraftsFolderId, manifest, recordFolder);
                        folders[DraftsFolderId] = draftsFolder;
                        draftsItems = draftsFolder.Items;
                    }

                    // Between two items is the safe point of this loop: `record` has saved the previous item's
                    // manifest line by then. A build that stops here leaves a store the manifest describes
                    // exactly, which can be resumed and torn down.
                    foreach (int ordinal in checkpoint.Steps(todo, "build item"))
                    {
                        CorpusItemSpec spec = plan.Describe(ordinal);
                        if (spec.IsUndated)
                        {
                            // An undated item is created in its kind's own default folder and stays there: no
                            // placement rung and no move.
                            try
                            {
                                if (!folderItems.TryGetValue(spec.FolderId, out dynamic? undatedItems))
                                {
                                    // The store's own default folder, found visible without a creating lookup,
                                    // or a stand-in when the store has none (ResolveFolder).
                                    if (!folders.TryGetValue(spec.FolderId, out dynamic? undatedFolder))
                                    {
                                        undatedFolder = ResolveFolder(store!, spec.FolderId, manifest, recordFolder);
                                        folders[spec.FolderId] = undatedFolder!;
                                    }

                                    undatedItems = undatedFolder!.Items;
                                    folderItems[spec.FolderId] = undatedItems!;
                                }

                                // A population whose items have to be undated in the index gets no removal
                                // attempt, because a PST refuses it (CreateUndatedItem). An all-kinds
                                // appointment or task gets its planned delivery time, and the manifest records
                                // what the store read back.
                                bool removeDeliveryTime = CorpusUndatedCriteria.StoreMustHoldNoDate(plan.Population!.UndatedCriterion);
                                CorpusUndatedDetail undatedDetail = plan.UndatedDetail(ordinal)!;
                                (string undatedId, string? undatedStoreId, string? removalRefused, DateTime? deliveryReadBack, string? deliveryRefused) =
                                    CreateUndatedItem((object)undatedItems!, spec, plan.BuildBody(spec), undatedDetail, removeDeliveryTime);
                                RequireSavedInTarget(ns!, undatedId, undatedStoreId, targetStoreId, ordinal, plan.Options.CorpusId);
                                var undatedLine = new CorpusManifestItem(
                                    ordinal,
                                    undatedId,
                                    spec.FolderId,
                                    spec.BodyBytes,
                                    undatedDetail.DeliveryUtc == null || deliveryReadBack == null
                                        ? null
                                        : CorpusManifest.FormatUtc(deliveryReadBack.Value));
                                manifest.Add(undatedLine);
                                record(undatedLine);
                                created++;
                                bytes += spec.BodyBytes;

                                // Refused only after it is recorded: the item is in the target store and the
                                // manifest names it, so corpus-teardown removes it.
                                RequireDeliveryTimeRemoved(ordinal, removalRefused);
                                RequirePlannedDeliveryTime(ordinal, undatedDetail.DeliveryUtc, deliveryReadBack, deliveryRefused);
                            }
                            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                            {
                                failed++;
                                firstError ??= ex.Message;
                            }

                            if ((created + failed) % progressEvery == 0)
                            {
                                progress(new BuildProgress(
                                    created, skipped, failed, todo.Count - created - failed, bytes, elapsed.Elapsed));
                            }

                            continue;
                        }

                        if (!folderItems.TryGetValue(spec.FolderId, out dynamic? items))
                        {
                            dynamic resolved = ResolveFolder(store!, spec.FolderId, manifest, recordFolder, plan.Population);
                            folders[spec.FolderId] = resolved;
                            items = resolved.Items;
                            folderItems[spec.FolderId] = items!;
                        }

                        dynamic? mail = null;
                        List<string> attachmentFiles = new();
                        try
                        {
                            // Flags and dates are written before any move, so the item arrives in the target
                            // folder in its final state and is not filed as a draft again on the way.
                            //
                            // A population item's recipients and attachments go on before the first save, the
                            // way a person composes one - for a post, after the conversion (CommitNewItem). Its
                            // sender and conversation are properties written after that save, and the flag
                            // write below saves them. A measurement-corpus item has none of these. On a store
                            // that is not the profile's default the rung is PostAsNote, whose first save stays
                            // in the store it was aimed at.
                            CorpusItemEnrichment? enrichment = plan.Enrich(ordinal);
                            Action<dynamic>? compose = null;
                            if (enrichment != null)
                            {
                                attachmentDirectory ??= NewAttachmentDirectory(plan.Options.CorpusId);
                                string directory = attachmentDirectory;
                                compose = m =>
                                {
                                    AddRecipients(m, enrichment);
                                    attachmentFiles = AddAttachments(m, enrichment, directory);
                                };
                            }

                            mail = CommitNewItem(
                                (object)ns!,
                                (object)(CorpusPlacement.CreatesInDrafts(placement) ? draftsItems! : items!),
                                placement,
                                spec.Subject,
                                plan.BuildBody(spec),
                                spec.IsRead,
                                compose,
                                targetStoreId,
                                out string? committedId,
                                out string? savedStoreId);
                            RequireSavedInTarget(ns!, committedId, savedStoreId, targetStoreId, ordinal, plan.Options.CorpusId);
                            if (enrichment != null)
                            {
                                ApplyEnrichmentProperties(mail!, enrichment);
                            }

                            // ApplyMessageFlags is the only place that writes the read state.
                            ApplyMessageFlags(mail!, spec.IsRead, CorpusPlacement.WritesSentFlag(placement));

                            DateTime? readBack = ApplyDates(
                                mail!, dateMethod, spec.ReceivedUtc + writeShift, spec.SentUtc + writeShift);

                            if (CorpusPlacement.RequiresMove(placement))
                            {
                                // A move issues a new EntryID. The manifest is the teardown's allowlist, so
                                // with the id from before the move in it, no item of this corpus could be
                                // deleted.
                                dynamic moved = mail!.Move(folders[spec.FolderId]);
                                Release(mail);
                                mail = moved;
                            }

                            string entryId = (string)mail!.EntryID;
                            var line = new CorpusManifestItem(
                                ordinal,
                                entryId,
                                spec.FolderId,
                                spec.BodyBytes,
                                readBack == null ? null : CorpusManifest.FormatUtc(readBack.Value));
                            manifest.Add(line);
                            record(line);
                            created++;
                            bytes += spec.BodyBytes;
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            failed++;
                            firstError ??= ex.Message;
                        }
                        finally
                        {
                            Release(mail);
                            DeleteQuietly(attachmentFiles);
                        }

                        if ((created + failed) % progressEvery == 0)
                        {
                            progress(new BuildProgress(
                                created, skipped, failed, todo.Count - created - failed, bytes, elapsed.Elapsed));
                        }
                    }

                    return new BuildOutcome(created, skipped, failed, bytes, elapsed.Elapsed, firstError);
                }
                finally
                {
                    if (attachmentDirectory != null)
                    {
                        DeleteDirectoryQuietly(attachmentDirectory);
                    }
                    Release(draftsItems);
                    foreach (dynamic items in folderItems.Values)
                    {
                        Release(items);
                    }
                    foreach (dynamic folder in folders.Values)
                    {
                        Release(folder);
                    }
                }
            });
    }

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
    /// The store's default folder <paramref name="folderId"/>, looked up without creating it
    /// (<see cref="CorpusDefaultFolders.Resolve"/>, over the product's <see cref="SpecialFolders"/>) and
    /// returned only when a person can see it (<see cref="IsVisibleFolder"/>). Null otherwise:
    /// <paramref name="resolution"/> says whether the store has no such folder or could not say, and
    /// <paramref name="invisible"/> that it named one outside the visible tree, which is what the Inbox of a
    /// PST attached with <c>AddStoreEx</c> resolves to. The caller releases what it gets.
    /// </summary>
    private static dynamic? ResolveVisibleDefaultFolder(
        object storeObject, int folderId, out OutlookComSession.DefaultFolderResolution resolution, out bool invisible)
    {
        dynamic store = storeObject;
        invisible = false;
        dynamic? session = null;
        try
        {
            session = store.Session;
            string? storeId = TryRead<string>(() => (string)store.StoreID);
            var special = new ComSpecialFolderStore(storeObject, (object)session!, storeId);
            resolution = CorpusDefaultFolders.Resolve(special, folderId, out object? folder);
            if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return null;
            }

            if (!IsVisibleFolder(storeObject, folder!))
            {
                invisible = true;
                Release(folder);
                return null;
            }

            return folder;
        }
        finally
        {
            Release(session);
        }
    }

    /// <summary>
    /// Whether <paramref name="folderObject"/> is a named folder under the store's root folder. It collects
    /// what <see cref="CorpusFolderVisibility.IsVisible"/> decides on by walking <c>Folder.Parent</c> up to the
    /// root folder, or to anything that is not a folder. Read-only.
    /// </summary>
    private static bool IsVisibleFolder(object storeObject, object folderObject)
    {
        dynamic store = storeObject;
        dynamic folder = folderObject;
        string? rootId = null;
        dynamic? root = null;
        try
        {
            root = store.GetRootFolder();
            rootId = TryRead<string>(() => (string)root!.EntryID);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            rootId = null;
        }
        finally
        {
            Release(root);
        }

        string? name = TryRead<string>(() => (string)folder.Name);
        var ancestors = new List<string?>();
        object? parent = TryRead<object>(() => (object)folder.Parent);
        try
        {
            for (int depth = 0; depth < 32 && parent != null; depth++)
            {
                object current = parent;
                string? id = TryRead<string>(() => (string)((dynamic)current).EntryID);
                ancestors.Add(id);
                if (id == null || string.Equals(id, rootId, StringComparison.OrdinalIgnoreCase))
                {
                    break;
                }

                parent = TryRead<object>(() => (object)((dynamic)current).Parent);
                Release(current);
            }
        }
        finally
        {
            Release(parent);
        }

        return CorpusFolderVisibility.IsVisible(name, ancestors, rootId);
    }

    /// <summary>
    /// The folder a build files default folder <paramref name="folderId"/>'s items in, never by a lookup that
    /// creates one: the store's own default folder when it is visible
    /// (<see cref="ResolveVisibleDefaultFolder"/>); else the root child named
    /// <see cref="CorpusFolderIds.StandInName"/> for it; else, only when <paramref name="create"/>, a new such
    /// stand-in - a Calendar, Contacts or Tasks folder for an undated kind, a mail folder for the rest. Null
    /// when the store cannot say whether it has the default folder, or has neither and nothing was to be
    /// created. <paramref name="isStandIn"/> says which was returned; the caller releases it.
    /// <para>
    /// So a store keeps its own shape. The bystander, a PST attached with <c>AddStoreEx</c>, is the testbed's
    /// store without arrival folders, and <c>Store.GetDefaultFolder</c> would create some of them in it. A
    /// stand-in is a visible folder whose name carries <see cref="CorpusManifest.CreatedFolderPrefix"/>, which
    /// only this builder writes, and the build records it in the manifest so a teardown removes it. A probe
    /// makes the same stand-in when it needs a target, and the build adopts it by name.
    /// </para>
    /// </summary>
    private static dynamic? ResolveTargetFolder(
        object storeObject,
        int folderId,
        bool create,
        out bool isStandIn,
        out OutlookComSession.DefaultFolderResolution resolution)
    {
        dynamic store = storeObject;
        isStandIn = false;
        dynamic? folder = ResolveVisibleDefaultFolder(storeObject, folderId, out resolution, out bool invisible);
        if (folder != null)
        {
            return folder;
        }

        if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
        {
            return null;
        }

        // Absent or invisible: either way the build files in a stand-in.
        _ = invisible;
        isStandIn = true;
        string name = CorpusFolderIds.StandInName(folderId);
        dynamic? root = null;
        dynamic? children = null;
        try
        {
            root = store.GetRootFolder();
            children = root!.Folders;
            int count = (int)children!.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic child = children[i];
                if (string.Equals(TryRead<string>(() => (string)child.Name), name, StringComparison.Ordinal))
                {
                    return child;
                }

                Release(child);
            }

            if (!create)
            {
                return null;
            }

            // Folders.Add with the kind's own OlDefaultFolders value - 9, 10 or 13 - makes the stand-in a
            // Calendar, Contacts or Tasks folder. Every other stand-in is a plain mail folder.
            return CorpusItemKinds.UndatedKindOfFolder(folderId) != null
                ? children.Add(name, folderId)
                : children.Add(name);
        }
        finally
        {
            Release(children);
            Release(root);
        }
    }

    /// <summary>
    /// Stops a build when an item's first save landed in another store, after deleting that item where it
    /// landed, by the two-key rule. The probe of the placement rung checks the same on a throwaway item first,
    /// so this should never throw. A store id that will not read does not count as another store: the census
    /// would find the item missing from its folder and fail.
    /// </summary>
    private static void RequireSavedInTarget(
        dynamic ns, string? entryId, string? savedStoreId, string targetStoreId, int ordinal, string corpusId)
    {
        if (savedStoreId == null || string.Equals(savedStoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        if (entryId != null)
        {
            DeleteOne(ns, savedStoreId, entryId, CorpusSafety.BuildEntryIdAllowlist(new[] { entryId }), corpusId);
        }

        throw new InvalidOperationException(
            "REFUSING to go on building: item " + ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture)
            + " was saved into ANOTHER store than the target - a write no allowlist named. It has been deleted from "
            + "there by the two-key rule. The placement and undated probes check exactly this on a throwaway item, so a "
            + "build should never get here; run corpus-probe and read its store column.");
    }

    /// <summary>
    /// Refuses the build when an all-kinds appointment or task does not carry its planned delivery time in the
    /// store: the write was refused, or the store reads back another instant. Called after the item is
    /// recorded, like <see cref="RequireDeliveryTimeRemoved"/>, so a teardown still removes it. An item with
    /// another instant would stand in the index's order where the plan did not put it.
    /// </summary>
    private static void RequirePlannedDeliveryTime(int ordinal, DateTime? planned, DateTime? readBack, string? refused)
    {
        if (planned == null)
        {
            return;
        }

        if (refused != null || readBack == null
            || Math.Abs((readBack.Value - planned.Value).TotalSeconds) > CorpusIndexCoverage.DateTolerance.TotalSeconds)
        {
            throw new InvalidOperationException(
                $"Population ordinal {ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture)}: its PLANNED delivery time "
                + $"{CorpusManifest.FormatUtc(planned.Value)} did not land in the store ("
                + (refused != null
                    ? "Outlook refused the write: " + refused
                    : readBack == null
                        ? "it reads back no delivery time"
                        : "it reads back " + CorpusManifest.FormatUtc(readBack.Value))
                + "). An all-kinds appointment or task is dated by the plan or not built at all (D62 (b)); the item is "
                + "recorded in the manifest, so corpus-teardown removes it.");
        }
    }

    /// <summary>
    /// Stops the build when an undated item's delivery time could not be removed. The item is in the target
    /// store and recorded in the manifest by then, so a teardown removes it. The undated probe checks the same
    /// first, so a build should never get here.
    /// </summary>
    private static void RequireDeliveryTimeRemoved(int ordinal, string? removalRefused)
    {
        if (removalRefused == null)
        {
            return;
        }

        throw new InvalidOperationException(
            "REFUSING to go on building: undated item " + ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture)
            + " keeps its delivery time - Outlook refused to remove it (" + removalRefused + "). It is in the target "
            + "store and recorded in the manifest, so corpus-teardown removes it. The undated probe checks this on a "
            + "throwaway item, so a build should never get here; run corpus-probe and read its undated lines.");
    }

    /// <summary>
    /// Writes PR_MESSAGE_FLAGS on an item that has never been saved: MSGFLAG_UNSENT and MSGFLAG_SUBMIT cleared,
    /// MSGFLAG_READ as asked. Like <see cref="ApplyMessageFlags"/> it derives the value from the current flags,
    /// but it does not save. MAPI lets MSGFLAG_UNSENT change only before a message's first save, and an item
    /// that is not unsent is one Outlook has no reason to file as a draft in the default store
    /// (<see cref="CorpusPlacementMethod.InPlaceReceived"/>).
    /// </summary>
    private static void WriteFlagsBeforeFirstSave(dynamic mail, bool isRead)
    {
        dynamic? accessor = null;
        try
        {
            accessor = mail.PropertyAccessor;
            int current = TryReadStruct(() => (int)accessor!.GetProperty(PrMessageFlags)) ?? MsgFlagUnsent;
            int wanted = current & ~MsgFlagSubmit & ~MsgFlagUnsent;
            wanted = isRead ? (wanted | MsgFlagRead) : (wanted & ~MsgFlagRead);
            accessor!.SetProperty(PrMessageFlags, wanted);
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary><c>OlItemType.olPostItem</c>.</summary>
    private const int OlPostItem = 6;

    /// <summary>
    /// Creates one dated item in the folder whose <c>Items</c> collection is <paramref name="itemsObject"/>,
    /// the way <paramref name="placement"/> makes one, and commits it with its first save. It returns the
    /// handle every later write goes through, a mail item whatever the rung. <paramref name="compose"/> adds a
    /// population item's recipients and attachments: before the first save for a mail rung, and after the
    /// conversion for <see cref="CorpusPlacementMethod.PostAsNote"/>, which has no recipients until it is a
    /// mail item. The save of the later flag write commits them.
    /// <para>
    /// <paramref name="entryId"/> is read as soon as the item is committed, and
    /// <paramref name="savedStoreId"/>, the store it was committed in, straight after, before anything that
    /// could throw: an item whose id nothing holds cannot be deleted, and an item Outlook filed in another
    /// store has to be deleted there. When the first save landed outside <paramref name="targetStoreId"/> the
    /// post is not converted; the caller refuses the rung, or the build, and deletes it where it is.
    /// </para>
    /// </summary>
    private static dynamic CommitNewItem(
        object nsObject,
        object itemsObject,
        CorpusPlacementMethod placement,
        string subject,
        string body,
        bool isRead,
        Action<dynamic>? compose,
        string targetStoreId,
        out string? entryId,
        out string? savedStoreId)
    {
        dynamic ns = nsObject;
        dynamic items = itemsObject;
        entryId = null;
        savedStoreId = null;
        dynamic? handle = null;
        try
        {
            if (!CorpusPlacement.CreatesAsPost(placement))
            {
                handle = items.Add(0);
                handle.Subject = subject;
                handle.Body = body;
                compose?.Invoke(handle);
                if (CorpusPlacement.WritesFlagsBeforeSave(placement))
                {
                    WriteFlagsBeforeFirstSave(handle, isRead);
                }

                handle.Save();
                entryId = TryRead<string>(() => (string)handle.EntryID);
                savedStoreId = SavedItemStoreId(handle);
                return handle;
            }

            handle = items.Add(OlPostItem);
            handle.Subject = subject;
            handle.Body = body;
            handle.Save();
            entryId = TryRead<string>(() => (string)handle.EntryID);
            savedStoreId = SavedItemStoreId(handle);
            if (entryId == null
                || (savedStoreId != null && !string.Equals(savedStoreId, targetStoreId, StringComparison.OrdinalIgnoreCase)))
            {
                return handle;
            }

            // The handle still is a PostItem after the conversion. Opening the item again by EntryID gives the
            // MailItem the store now holds.
            handle.MessageClass = "IPM.Note";
            handle.Save();
            Release(handle);
            handle = null;
            handle = ns.GetItemFromID(entryId, targetStoreId);
            compose?.Invoke(handle);
            return handle;
        }
        catch
        {
            // The caller has no handle yet, so this one is released here. It already has entryId and
            // savedStoreId (out), so its finally can delete a committed item.
            Release(handle);
            throw;
        }
    }

    /// <summary>
    /// The StoreID of the store a saved item is in - its parent folder's - or null when that will not read.
    /// </summary>
    private static string? SavedItemStoreId(dynamic item)
    {
        dynamic? parent = null;
        try
        {
            parent = TryRead<object>(() => (object)item.Parent);
            return parent == null ? null : TryRead<string>(() => (string)((dynamic)parent).StoreID);
        }
        finally
        {
            Release(parent);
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
    /// every subject of either kind. The ordinal parse of the row's own subject decides.
    /// </summary>
    private static void CollectCorpusItems(
        dynamic folder,
        int folderId,
        string corpusId,
        List<ScanRow> rows,
        ref int legacyTagged,
        ComStaCheckpoint checkpoint)
    {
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
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            // A folder whose table will not open is skipped; the teardown's final count is what fails the run.
        }
        finally
        {
            // Added when the walk failed halfway too: a partial count still tells the caller that there are
            // such items.
            legacyTagged += legacyHere;
            Release(table);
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

    /// <summary>
    /// The folder a build files default folder <paramref name="folderId"/>'s items in: the stand-in the
    /// manifest already records for it, else what <see cref="ResolveTargetFolder"/> finds or makes. A stand-in
    /// is recorded in the manifest before any item is filed into it, so a teardown can remove it. A
    /// population's subfolder comes from <see cref="ResolvePopulationFolder"/>.
    /// <para>
    /// Throws when the store cannot say whether it has the folder: what cannot be proven absent is not assumed
    /// absent.
    /// </para>
    /// </summary>
    private static dynamic ResolveFolder(
        dynamic store,
        int folderId,
        CorpusManifest manifest,
        Action<CorpusManifestFolder> recordFolder,
        CorpusPopulation? population = null)
    {
        CorpusPopulationFolder? subfolder = population?.FolderOf(folderId);
        if (subfolder != null)
        {
            return ResolvePopulationFolder(store, subfolder, manifest, recordFolder, population!);
        }

        foreach (CorpusManifestFolder known in manifest.Folders)
        {
            if (known.FolderId == folderId)
            {
                try
                {
                    return store.Session.GetFolderFromID(known.EntryId);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    break; // recorded stand-in is gone - find or make a fresh one
                }
            }
        }

        dynamic? folder = ResolveTargetFolder((object)store, folderId, create: true, out bool isStandIn, out _);
        if (folder == null)
        {
            throw new InvalidOperationException(
                "REFUSING to build: the store cannot say whether it has its default folder "
                + folderId.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " (its designation would not read), so neither that folder nor a stand-in can be chosen safely.");
        }

        if (isStandIn)
        {
            var record = new CorpusManifestFolder((string)folder.EntryID, CorpusFolderIds.StandInName(folderId), folderId);
            manifest.Add(record);
            recordFolder(record);
        }

        return folder;
    }

    /// <summary>
    /// A population's subfolder: the one the manifest already records, else a child of the parent default
    /// folder with exactly that name, else a new one. In the last two cases it is recorded in the manifest
    /// before any item is filed into it, so a teardown can remove it.
    /// <para>
    /// An existing child can be reused because its name carries
    /// <see cref="CorpusManifest.CreatedFolderPrefix"/>, which only this builder writes: a build that stopped
    /// between creating a folder and writing its manifest line leaves one that no manifest records. A teardown
    /// removes a created folder only when it is empty, its EntryID is recorded and its name carries the prefix.
    /// </para>
    /// </summary>
    private static dynamic ResolvePopulationFolder(
        dynamic store,
        CorpusPopulationFolder subfolder,
        CorpusManifest manifest,
        Action<CorpusManifestFolder> recordFolder,
        CorpusPopulation population)
    {
        foreach (CorpusManifestFolder known in manifest.Folders)
        {
            if (known.FolderId == subfolder.FolderId)
            {
                try
                {
                    return store.Session.GetFolderFromID(known.EntryId);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    break; // recorded folder is gone - find or make a fresh one
                }
            }
        }

        dynamic? parent = null;
        dynamic? children = null;
        try
        {
            parent = ResolveFolder(store, subfolder.ParentFolderId, manifest, recordFolder, population);
            children = parent!.Folders;
            int count = (int)children!.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic child = children[i];
                string? name = TryRead<string>(() => (string)child.Name);
                if (string.Equals(name, subfolder.Name, StringComparison.Ordinal))
                {
                    var existing = new CorpusManifestFolder((string)child.EntryID, subfolder.Name, subfolder.FolderId);
                    manifest.Add(existing);
                    recordFolder(existing);
                    return child;
                }

                Release(child);
            }

            dynamic created = children.Add(subfolder.Name);
            var record = new CorpusManifestFolder((string)created.EntryID, subfolder.Name, subfolder.FolderId);
            manifest.Add(record);
            recordFolder(record);
            return created;
        }
        finally
        {
            Release(children);
            Release(parent);
        }
    }

    /// <summary>
    /// Adds the planned To and Cc rows to an item before its first save, or, for a post converted to a note
    /// (<see cref="CorpusPlacementMethod.PostAsNote"/>), straight after the conversion. Each is a
    /// <see cref="CorpusCorrespondent.ToRecipientSpec"/> resolved to a one-off entry; for the store's owner,
    /// whose name is an address, that is the bare address, because Outlook refuses to resolve
    /// <c>Name &lt;address&gt;</c> for it. Every address is under <c>.invalid</c> and a population is built in
    /// a profile without a mail account, so nothing here can send; resolving is what makes the index record the
    /// address. The read-back judges whether each row resolved, by comparing addresses.
    /// </summary>
    private static void AddRecipients(dynamic mail, CorpusItemEnrichment enrichment)
    {
        dynamic? recipients = null;
        try
        {
            recipients = mail.Recipients;
            foreach (CorpusRecipient planned in enrichment.Recipients)
            {
                dynamic? recipient = null;
                try
                {
                    recipient = recipients!.Add(planned.Person.ToRecipientSpec());
                    recipient!.Type = planned.Kind == CorpusRecipientKind.To ? 1 : 2;
                    _ = recipient.Resolve();
                }
                finally
                {
                    Release(recipient);
                }
            }
        }
        finally
        {
            Release(recipients);
        }
    }

    /// <summary>
    /// Attaches the planned files by value. Each is written to <paramref name="directory"/> under its own file
    /// name, because Outlook names the attachment after the file, and returned so the caller can delete it once
    /// the item is saved.
    /// </summary>
    private static List<string> AddAttachments(dynamic mail, CorpusItemEnrichment enrichment, string directory)
    {
        var written = new List<string>();
        if (enrichment.Attachments.Count == 0)
        {
            return written;
        }

        dynamic? attachments = null;
        try
        {
            attachments = mail.Attachments;
            foreach (CorpusAttachment planned in enrichment.Attachments)
            {
                string path = Path.Combine(directory, planned.FileName);
                File.WriteAllBytes(path, planned.Content);
                written.Add(path);
                dynamic? added = null;
                try
                {
                    added = attachments!.Add(path);
                }
                finally
                {
                    Release(added);
                }
            }
        }
        finally
        {
            Release(attachments);
        }

        return written;
    }

    /// <summary>
    /// Writes the sender and, for an item in a conversation, the conversation topic and index, all through the
    /// PropertyAccessor: the object model has no setter for them. The flag write that follows saves the item.
    /// </summary>
    private static void ApplyEnrichmentProperties(dynamic mail, CorpusItemEnrichment enrichment)
    {
        dynamic? accessor = null;
        try
        {
            accessor = mail.PropertyAccessor;
            accessor!.SetProperty(PrSenderName, enrichment.Sender.Name);
            accessor.SetProperty(PrSenderAddrType, "SMTP");
            accessor.SetProperty(PrSenderEmailAddress, enrichment.Sender.Address);
            accessor.SetProperty(PrSenderSmtpAddress, enrichment.Sender.Address);
            accessor.SetProperty(PrSentRepresentingName, enrichment.Sender.Name);
            accessor.SetProperty(PrSentRepresentingAddrType, "SMTP");
            accessor.SetProperty(PrSentRepresentingEmailAddress, enrichment.Sender.Address);
            accessor.SetProperty(PrSentRepresentingSmtpAddress, enrichment.Sender.Address);
            byte[]? index = enrichment.ConversationIndex;
            if (index != null)
            {
                accessor.SetProperty(PrConversationTopic, enrichment.ConversationTopic ?? string.Empty);
                accessor.SetProperty(PrConversationIndex, index);
            }
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>
    /// A scratch directory for the attachment files one run writes and deletes again. Named after
    /// the corpus and unique per run, so two runs never share one.
    /// </summary>
    private static string NewAttachmentDirectory(string corpusId)
    {
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-Corpus-" + corpusId + "-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        return directory;
    }

    private static void DeleteQuietly(IEnumerable<string> paths)
    {
        foreach (string path in paths)
        {
            try
            {
                File.Delete(path);
            }
            catch (IOException)
            {
                // It stays in the run's own scratch directory, which is removed at the end.
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }

    private static void DeleteDirectoryQuietly(string directory)
    {
        try
        {
            Directory.Delete(directory, recursive: true);
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }

    /// <summary>
    /// Writes the dates of one saved item with <paramref name="method"/> and returns the received time the item
    /// reports afterwards, or null when it cannot be read. Throws when the rung fails: the probe showed that it
    /// works on this store, and a build must not go on with undated items.
    /// </summary>
    private static DateTime? ApplyDates(
        dynamic mail, CorpusDateWriteMethod method, DateTime receivedUtc, DateTime sentUtc)
    {
        switch (method)
        {
            case CorpusDateWriteMethod.None:
                break;

            case CorpusDateWriteMethod.ObjectModel:
                // SentOn is read-only in the object model, so this rung writes only the delivery half.
                mail.ReceivedTime = receivedUtc;
                mail.Save();
                break;

            default:
                // Dates only. ApplyMessageFlags writes MSGFLAG_UNSENT, which decides which folder an item lives
                // in and not how it is dated.
                dynamic? accessor = null;
                try
                {
                    accessor = mail.PropertyAccessor;
                    accessor.SetProperty(PrMessageDeliveryTime, receivedUtc);
                    accessor.SetProperty(PrClientSubmitTime, sentUtc);
                }
                finally
                {
                    Release(accessor);
                }

                mail.Save();
                break;
        }

        return TryReadStruct(() => ((DateTime)mail.ReceivedTime).ToUniversalTime());
    }

    /// <summary>
    /// One rung, one throwaway item: create, date, save, open again by EntryID, read the date back, then ask
    /// with a DASL restriction on either side of the instant whether it selects the item. Deletes the probe
    /// item before returning, by the two-key rule.
    /// </summary>
    private static CorpusDateProbe RunOneProbe(
        dynamic ns,
        dynamic folder,
        dynamic? drafts,
        string storeId,
        string corpusId,
        CorpusDateWriteMethod method,
        CorpusPlacementMethod placement,
        DateTime requestedUtc,
        DateTime writeUtc,
        ComStaCheckpoint checkpoint)
    {
        dynamic? items = null;
        dynamic? mail = null;
        string? entryId = null;
        string deleteFrom = storeId;
        try
        {
            // Made with the placement the build will use. An unsent item is filed in Drafts, so the Inbox's
            // table would not hold it, and "the date does not select it" would be indistinguishable from "it is
            // in another folder".
            dynamic source = CorpusPlacement.CreatesInDrafts(placement) ? drafts! : folder;
            items = source.Items;

            // The id is read as soon as the item is committed, because ApplyMessageFlags, ApplyDates and Move
            // can all throw before it is read again below. An item saved outside the target store is deleted
            // there. RunOnePlacementProbe says more about both.
            mail = CommitNewItem(
                (object)ns, (object)items!, placement, ProbeSubject(corpusId, "date " + method), "date fidelity probe",
                isRead: true, compose: null, storeId, out entryId, out string? savedStoreId);
            if (savedStoreId != null && !string.Equals(savedStoreId, storeId, StringComparison.OrdinalIgnoreCase))
            {
                deleteFrom = savedStoreId;
                return new CorpusDateProbe(method, requestedUtc, writeUtc, null, false, false,
                    "its first save landed in another store - a write no allowlist named");
            }

            ApplyMessageFlags(mail!, isRead: true, clearUnsent: CorpusPlacement.WritesSentFlag(placement));

            DateTime? readBack;
            try
            {
                readBack = ApplyDates(mail!, method, writeUtc, writeUtc);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusDateProbe(method, requestedUtc, writeUtc, null, false, false, ex.Message);
            }

            if (CorpusPlacement.RequiresMove(placement))
            {
                dynamic moved = mail!.Move(folder);
                Release(mail);
                mail = moved;
            }

            // Read again: a move issues a new EntryID.
            entryId = (string)mail!.EntryID;
            Release(mail);
            mail = null;

            // Opened again by EntryID: the question is what the store holds, not what the handle it was written
            // through says.
            dynamic? reopened = null;
            try
            {
                reopened = ns.GetItemFromID(entryId, storeId);
                readBack = TryReadStruct(() => ((DateTime)reopened!.ReceivedTime).ToUniversalTime());
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusDateProbe(method, requestedUtc, writeUtc, null, false, false, ex.Message);
            }
            finally
            {
                Release(reopened);
            }

            TableLookup inside = TableFind(
                folder,
                DateWindowFilter(corpusId, requestedUtc.AddDays(-1), requestedUtc.AddDays(1)),
                entryId!,
                checkpoint);
            TableLookup outside = TableFind(
                folder, DateWindowFilter(corpusId, requestedUtc.AddDays(2), null), entryId!, checkpoint);
            if (inside == TableLookup.Inconclusive || outside == TableLookup.Inconclusive)
            {
                // An error and not a negative result: a rung that could not be checked did not fail, and
                // calling it a failure would send the ladder on to a worse method.
                return new CorpusDateProbe(
                    method, requestedUtc, writeUtc, readBack, false, false,
                    "the folder table could not answer whether the item is in the window "
                    + "(row cap reached, or the table could not be read)");
            }

            return new CorpusDateProbe(
                method, requestedUtc, writeUtc, readBack,
                inside == TableLookup.Found, outside == TableLookup.NotFound, null);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusDateProbe(method, requestedUtc, writeUtc, null, false, false, ex.Message);
        }
        finally
        {
            Release(mail);
            Release(items);
            if (entryId != null)
            {
                HashSet<string> allowlist = CorpusSafety.BuildEntryIdAllowlist(new[] { entryId });
                DeleteOne(ns, deleteFrom, entryId, allowlist, corpusId);
            }
        }
    }

    /// <summary>
    /// A DASL restriction on the received date, narrowed to this corpus's probe items. Date literals come from
    /// <see cref="DaslDateLiteral"/>, in the year-first form: Outlook parses them in the machine's locale, and
    /// a day-first literal returns the wrong rows without an error.
    /// </summary>
    private static string DateWindowFilter(string corpusId, DateTime fromUtc, DateTime? toUtc)
    {
        // Narrowed to the probe ordinal, not to the whole corpus. In a large store an open-ended "newer than X"
        // returns thousands of rows, the walk stops at its cap, and "not found" would mean "not reached".
        string received = "\"urn:schemas:httpmail:datereceived\"";
        string filter = "@SQL=(\"urn:schemas:httpmail:subject\" LIKE '%"
            + CorpusPlan.DaslSubjectFragment(corpusId, CorpusPlan.ProbeOrdinal) + "%')"
            + " AND (" + received + " >= '" + DaslDateLiteral.FormatUtc(fromUtc) + "')";
        if (toUtc != null)
        {
            filter += " AND (" + received + " < '" + DaslDateLiteral.FormatUtc(toUtc.Value) + "')";
        }

        return filter;
    }

    /// <summary>What a table lookup for one item concluded.</summary>
    private enum TableLookup
    {
        /// <summary>The table returned the item.</summary>
        Found,

        /// <summary>The table was walked to its end and the item was not in it.</summary>
        NotFound,

        /// <summary>
        /// The question was not answered: the row cap was reached with rows still to come, or the table could
        /// not be read. Kept apart from <see cref="NotFound"/>, because an item that was not reached is not an
        /// item that is absent, and reading it as absent refuses a placement that works.
        /// </summary>
        Inconclusive,
    }

    /// <summary>A lookup as <see cref="CorpusUndatedTable.Verdict"/> takes it: found, not found, or no answer.</summary>
    private static bool? Answer(TableLookup lookup)
        => lookup switch
        {
            TableLookup.Found => true,
            TableLookup.NotFound => false,
            _ => null,
        };

    /// <summary>
    /// Asks a folder's table whether it carries one specific item. The filter has to return roughly that one
    /// item: <see cref="ProbeTableRowCap"/> only bounds a runaway walk, and reaching it is reported as
    /// <see cref="TableLookup.Inconclusive"/>.
    /// </summary>
    private static TableLookup TableFind(
        dynamic folder, string filter, string entryId, ComStaCheckpoint checkpoint)
    {
        dynamic? table = null;
        try
        {
            table = folder.GetTable(filter);
            int walked = 0;
            while (walked < ProbeTableRowCap)
            {
                // A walk that was told to stop has not answered the question.
                if (!checkpoint.Step("table row"))
                {
                    return TableLookup.Inconclusive;
                }

                if ((bool)table.EndOfTable)
                {
                    return TableLookup.NotFound;
                }

                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    walked++;
                    object[] values = (object[])row.GetValues();
                    if (values.Length > 0 && values[0] is string id
                        && string.Equals(id, entryId, StringComparison.OrdinalIgnoreCase))
                    {
                        return TableLookup.Found;
                    }
                }
                finally
                {
                    Release(row);
                }
            }

            return TableLookup.Inconclusive;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return TableLookup.Inconclusive;
        }
        finally
        {
            Release(table);
        }
    }

    private static T? TryRead<T>(Func<T> read)
        where T : class
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return null;
        }
    }

    private static T? TryReadStruct<T>(Func<T> read)
        where T : struct
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return null;
        }
    }

    /// <summary>
    /// The store with this display name, or null.
    /// <para>
    /// It takes no <see cref="ComStaCheckpoint"/>, unlike the loops in this class. A profile holds a handful of
    /// stores, so the walk is short, and a cancelled one would have to return null, which callers report as
    /// "Store not found" - a false cause for a run that timed out.
    /// </para>
    /// </summary>
    private static dynamic? FindStore(dynamic stores, string storeDisplayName) =>
        OutlookAutomation.FindStore((object)stores, storeDisplayName);

    private static dynamic CreateOutlookApplication() => OutlookAutomation.CreateApplication();

    /// <summary>
    /// The one way a corpus operation reaches Outlook: on the STA, under <paramref name="workSilence"/>, with
    /// Outlook, its namespace bound for the cold start and the profile's stores, handed to
    /// <paramref name="work"/> and released afterwards, whatever it did. What else an operation opens it
    /// releases itself.
    /// </summary>
    private static T WithOutlook<T>(string operation, TimeSpan? workSilence, Func<dynamic, dynamic, ComStaCheckpoint, T> work)
    {
        return RunSta(operation, workSilence, checkpoint =>
        {
            dynamic app = CreateOutlookApplication();
            object? ns = null;
            object? stores = null;
            try
            {
                ns = BindNamespace(app, checkpoint);
                stores = ((dynamic)ns).Stores;
                return work(ns!, stores!, checkpoint);
            }
            finally
            {
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// <see cref="WithOutlook"/> for an operation that works in one store: the store called
    /// <paramref name="storeDisplayName"/>, handed to <paramref name="work"/> and released before the stores,
    /// the namespace and Outlook. When it is missing and <paramref name="notFound"/> is given, the run is
    /// refused as "Store not found for <paramref name="notFound"/>."; without it, <paramref name="work"/> gets
    /// null.
    /// </summary>
    private static T WithCorpusStore<T>(
        string operation,
        TimeSpan? workSilence,
        string storeDisplayName,
        string? notFound,
        Func<dynamic, dynamic, ComStaCheckpoint, T> work)
    {
        return WithOutlook(operation, workSilence, (ns, stores, checkpoint) =>
        {
            object? store = FindStore(stores, storeDisplayName);
            try
            {
                if (store == null && notFound != null)
                {
                    throw new InvalidOperationException("Store not found for " + notFound + ".");
                }

                // Null only when notFound is null: those operations report a missing store themselves.
                return work((object)ns, store!, checkpoint);
            }
            finally
            {
                Release(store);
            }
        });
    }

    /// <summary>
    /// Runs <paramref name="work"/> on its own STA thread under two bounds: a cold-start allowance, and
    /// <paramref name="workSilence"/>, how long the run may go without a safe point once Outlook has answered.
    /// <see cref="ComStaBudget"/> says why the two are separate, and <see cref="ComStaRunner"/> what happens
    /// when one expires.
    /// <para>
    /// The build, the teardown, the scan and the enrichment read-back pass null: a corpus of tens of thousands
    /// of items takes hours, and abandoning a build in the middle of a write leaves an item without a manifest
    /// line. They still have the cold-start allowance, so an Outlook that never answers ends in an error and
    /// not in an endless wait.
    /// </para>
    /// </summary>
    private static T RunSta<T>(string operation, TimeSpan? workSilence, Func<ComStaCheckpoint, T> work)
        => ComStaRunner.Run(operation, ComStaBudget.For(workSilence), work);

    /// <summary>
    /// Binds the MAPI namespace, reads the name of the profile it bound, and tells
    /// <paramref name="checkpoint"/> that the cold start is over.
    /// <para>
    /// From then on the work bound counts instead of the cold-start allowance. The profile name goes along
    /// because this tool logs on with the default profile and not with whatever Outlook a person has open, so a
    /// refusal has to say which profile it judged.
    /// </para>
    /// </summary>
    private static dynamic BindNamespace(dynamic app, ComStaCheckpoint checkpoint)
    {
        dynamic ns = app.GetNamespace("MAPI");

        // Read inside the cold start, because the first property read off a just-started Outlook is part of the
        // start. A name that cannot be read is reported as unknown and does not fail the run.
        checkpoint.OutlookBound(TryRead<string>(() => (string)ns.CurrentProfileName));
        return ns;
    }

    private static void Release(object? comObject) => ComObjects.Release(comObject);
}
