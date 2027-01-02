// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// The probes: throwaway items that show whether a store keeps what a build would write.
public static partial class ComCorpusMailbox
{
    /// <summary>How many rows a probe's verification table may walk before giving up.</summary>
    private const int ProbeTableRowCap = 2_000;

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
}
