// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// Building a corpus or a population: the loop over the missing items, and the folders they go in.
public static partial class ComCorpusMailbox
{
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

                    if (CorpusPlacement.GoesThroughDrafts(placement))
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

                                // An appointment or a task gets its planned delivery time, and the manifest
                                // records what the store read back.
                                CorpusUndatedDetail undatedDetail = plan.UndatedDetail(ordinal)!;
                                (string undatedId, string? undatedStoreId, DateTime? deliveryReadBack, string? deliveryRefused) =
                                    CreateUndatedItem((object)undatedItems!, spec, plan.BuildBody(spec), undatedDetail);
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
                                (object)(CorpusPlacement.GoesThroughDrafts(placement) ? draftsItems! : items!),
                                placement,
                                spec.Subject,
                                plan.BuildBody(spec),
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

                            if (CorpusPlacement.GoesThroughDrafts(placement))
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
    /// Stops a build when an item's first save landed in another store, after deleting that item where it
    /// landed, by the two-key rule. The probe of the placement rung checks the same on a throwaway item first,
    /// so this should never throw. A store id that will not read does not count as another store: the census
    /// would find the item missing from its folder and fail. No manifest names the item, so the message says what
    /// became of it and how to find it.
    /// </summary>
    public static void RequireSavedInTarget(
        object ns, string? entryId, string? savedStoreId, string targetStoreId, int ordinal, string corpusId)
    {
        if (savedStoreId == null || string.Equals(savedStoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        bool deleted = entryId != null && DeleteOne(
            ns, savedStoreId, entryId, CorpusSafety.BuildEntryIdAllowlist(new[] { entryId }), corpusId) == DeleteVerdict.Deleted;

        throw new InvalidOperationException(
            "REFUSING to go on building: item " + ordinal.ToString(System.Globalization.CultureInfo.InvariantCulture)
            + " was saved into ANOTHER store than the target - a write no allowlist named. "
            + (deleted
                ? "It was deleted there by the two-key rule, which leaves it in that store's Deleted Items"
                : "It is STILL THERE: nothing deleted it")
            + ". Store: " + savedStoreId + "; EntryID when it was saved: " + (entryId ?? "(unreadable)")
            + ". The placement and undated probes check exactly this on a throwaway item, so a "
            + "build should never get here; run corpus-probe and read its store column.");
    }

    /// <summary>
    /// Refuses the build when an all-kinds appointment or task does not carry its planned delivery time in the
    /// store: the write was refused, or the store reads back another instant. Called after the item is
    /// recorded, so a teardown still removes it. An item with another instant would stand in the index's order
    /// where the plan did not put it.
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
                + "). An all-kinds appointment or task is dated by the plan or not built at all; the item is "
                + "recorded in the manifest, so corpus-teardown removes it.");
        }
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
                if (OpenToBuildIn((object)store, known) is { } standIn)
                {
                    return standIn;
                }

                break; // recorded stand-in is gone - find or make a fresh one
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
    /// A folder the manifest records, to file items in; null when it is gone. Refuses one that has another name now: somebody
    /// uses it for something else.
    /// </summary>
    public static object? OpenToBuildIn(object store, CorpusManifestFolder recorded)
    {
        try
        {
            object folder = OpenRecordedFolder(store, recorded, out bool renamed);
            if (!renamed)
            {
                return folder;
            }

            Release(folder);
        }
        catch (Exception ex) when (SaysItIsGone(ex))
        {
            return null;
        }

        throw new InvalidOperationException(
            "REFUSING to build: the folder the manifest records as '" + recorded.Name + "' has another name now. Give it its name "
            + "back, or tear the corpus down and build it again.");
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
                if (OpenToBuildIn((object)store, known) is { } recorded)
                {
                    return recorded;
                }

                break; // recorded folder is gone - find or make a fresh one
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
}
