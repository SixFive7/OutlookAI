using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// TEST-ONLY Outlook COM helper for the D20 round-trip grant: sends a tagged mail from
/// the designated test hub TO ITSELF, and deletes ONLY artifacts that carry both the
/// [OutlookAI-McpTest] tag and this run's unique marker (S3 double-match rule).
/// Deliberately lives in the test project - the shipped Phase-2 server has zero
/// send/delete surface (S1). Each call runs on its own short-lived STA thread.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The live tier's tag without its brackets, and its one spelling (Q154): <see cref="SubjectTag"/> and
    /// <see cref="TestFolderNamePrefix"/> are made of it. It is also what a DASL <c>LIKE</c> prefilter matches, since
    /// a <c>[</c> inside a LIKE pattern opens a character class - the mechanism that destroyed real mail in the
    /// 2026-07-25 incident. <c>T1/CorpusTagSeparationTests</c> keeps the corpus tag apart from it.
    /// </summary>
    public const string TagText = "OutlookAI-McpTest";

    /// <summary>The S3 subject tag every test artifact must carry.</summary>
    public const string SubjectTag = "[" + TagText + "]";

    /// <summary>
    /// Name prefix every TEST FOLDER must carry (D39 move tests). Folder cleanup
    /// matches this with ordinal Contains via the tested helpers only - never shell
    /// patterns (the 7d standing rule).
    /// </summary>
    public const string TestFolderNamePrefix = TagText + "-Folder";

    /// <summary>
    /// Whether <paramref name="subject"/> carries <see cref="SubjectTag"/>, matched ORDINALLY: the tag test behind
    /// every delete, move and refusal of this class and of every sweep (S3; AGENTS.md mailbox-safety rule 2 -
    /// never a pattern, never a culture). A missing subject carries nothing.
    /// </summary>
    public static bool CarriesSubjectTag([NotNullWhen(true)] string? subject)
    {
        return subject != null && subject.Contains(SubjectTag, StringComparison.Ordinal);
    }

    /// <summary>
    /// Whether <paramref name="subject"/> mentions <see cref="SubjectTag"/> in any letter case: the test of the
    /// READING filters, which leave test artifacts out of what a search, a census or a ground truth counts. Never a
    /// delete's test - that is <see cref="CarriesSubjectTag"/>, which is ordinal.
    /// </summary>
    public static bool MentionsSubjectTag([NotNullWhen(true)] string? subject)
    {
        return subject != null && subject.Contains(SubjectTag, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A subject for a test item of this run: the tag, the run's marker, then the label.</summary>
    public static string TaggedSubject(string runMarker, string label)
    {
        return SubjectTag + " " + runMarker + " " + label;
    }

    /// <summary>
    /// Default-folder ids swept for tagged artifacts: Drafts, Inbox, Sent Items, the
    /// OUTBOX, the SYNC ISSUES subtree, in the hub also Contacts and then the Calendar
    /// (<see cref="FoldersToSweep"/>), then Deleted Items LAST so the final pass
    /// purges what Delete() moved there.
    /// <para>
    /// The Sync Issues subtree (20 Sync Issues, 19 Conflicts, 21 Local Failures,
    /// 22 Server Failures) was added after a tagged test item was found stranded in
    /// the hub's Local Failures folder: a cached-Exchange store can file a copy of a
    /// test artifact there on its own, and nothing swept it. Those folders hold
    /// hundreds of items, not the ~100k an archive holds, so counting them is cheap.
    /// </para>
    /// <para>
    /// The Outbox (4) joined them for the same reason: when Outlook is running HEADLESS
    /// it may not dispatch a queued self-send, so the test mail sits in the Outbox, the
    /// arrival wait times out, and the artifact outlives its own cleanup - observed on a
    /// full-suite run whose Outlook had been started by the tests themselves. Deleting
    /// there is S3-legal (tag AND marker must both match) and cannot touch real mail.
    /// </para>
    /// <para>
    /// ⚠ Deliberately WITHOUT the Archive folder: business-store archives hold ~100k
    /// items and a LIKE count over them takes minutes - adding 39 here made the
    /// cross-account sweeps time out (live-bitten 2026-07-26). Hub-scoped D39
    /// cleanups pass <see cref="HubSweepFolderIdsWithArchive"/> explicitly instead.
    /// </para>
    /// </summary>
    private static readonly int[] SweepFolderIds = { 16, 6, 5, 4, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// Sweep set for the TINY test hub only (D39): includes the designated Archive
    /// folder (39) so archive_mail artifacts are counted and purged. Never use
    /// against business stores (their archives are huge - see SweepFolderIds).
    /// </summary>
    public static readonly int[] HubSweepFolderIdsWithArchive = { 16, 6, 5, 39, 4, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// The Sync Issues subtree ids, exposed so a targeted purge can name them
    /// (olFolderSyncIssues 20, olFolderConflicts 19, olFolderLocalFailures 21,
    /// olFolderServerFailures 22).
    /// </summary>
    public static readonly int[] SyncIssuesFolderIds = { 20, 19, 21, 22 };

    /// <summary>
    /// Rows the tripwire census asks a folder table for in one <c>Table.GetArray</c> call.
    /// <para>
    /// This is the number that turned the census from unaffordable into cheap, so it is
    /// worth saying what it trades. Upwards it saves round trips: at 200 the whole
    /// 25,000-item per-store budget (QUESTIONS.md Q9 (b); 3,000 until 2026-12-21) costs about
    /// 125 calls, where the old item-by-item walk spent 15,000 on 3,000 items. Downwards it
    /// bounds what one call materialises in this process - up to 200 rows of EntryIDs and
    /// SUBJECTS at a time, which is the only moment another mailbox's subjects exist here at
    /// all (they are projected to one boolean each and dropped; S3/S4). 200 keeps that
    /// transient small while leaving the round-trip saving essentially complete.
    /// </para>
    /// </summary>
    public const int CensusTableRowBatch = 200;

    /// <summary>
    /// How long any ordinary mailer STA operation may run before the join gives up and calls
    /// it a timeout. Unchanged at three minutes: it is a HANG detector for a wedged Outlook,
    /// not a work allowance, and every operation it covers is a handful of COM calls.
    /// </summary>
    internal static readonly TimeSpan DefaultStaBudget = TimeSpan.FromMinutes(3);

    /// <summary>
    /// The census's own STA join, and the rung directly above
    /// <see cref="CensusIdentityPlan.DefaultIdentityTimeBudgetMs"/>.
    /// <para>
    /// DERIVED rather than chosen, and the derivation is the point. The identity walk now
    /// stops itself after its own budget and lets the store be counted; that can only happen
    /// if the join outlives the budget by enough to finish the counting underneath it. Set
    /// them equal - or leave the census on the ordinary 3-minute join, which is what it had
    /// before - and the outer timer fires first, killing a census that was working perfectly
    /// well inside its own budget and refusing the whole live tier. This repository has
    /// already shipped that failure once (the inner sweep budget equal to the outer deadline,
    /// 2026-08-18), which is why the ordering is pinned in T1 rather than left to reading.
    /// </para>
    /// </summary>
    internal static readonly TimeSpan CensusStaBudget =
        TimeSpan.FromMilliseconds(CensusIdentityPlan.DefaultIdentityTimeBudgetMs) + DefaultStaBudget;

    /// <summary>
    /// Sends a mail from <paramref name="smtpAddress"/> to itself (refuses to run when
    /// that account is not in the profile - the D20 grant is hub-to-hub
    /// only). Returns the UTC send timestamp. With <paramref name="plainText"/> the mail is a plain-text one; without it
    /// Outlook makes it in the format it writes new mail in, HTML on every test guest. With <paramref name="heldFor"/> Outlook
    /// is told to deliver it no sooner than that from now, so it waits in the Outbox and the caller takes it back from there.
    /// </summary>
    public static DateTime SendSelfMail(
        string smtpAddress, string subject, string body, string? attachmentPath, bool plainText = false, TimeSpan? heldFor = null)
    {
        return SendSelfMailWithAttachments(
            smtpAddress, subject, body, attachmentPath == null ? null : new[] { attachmentPath }, plainText ? 1 : null, heldFor: heldFor);
    }

    /// <summary>
    /// As above with SEVERAL attachments - the attachment-recall proof needs a mail
    /// carrying more than one attachment type at once (soak fix 16).
    /// </summary>
    /// <param name="bodyFormat">
    /// Outlook's <c>BodyFormat</c> for the mail - 1 plain text, 3 rich text - or null for what this Outlook writes by itself.
    /// </param>
    /// <param name="html">Whether <paramref name="body"/> is HTML, which a body format given then turns into that format.</param>
    public static DateTime SendSelfMailWithAttachments(
        string smtpAddress, string subject, string body, IReadOnlyList<string>? attachmentPaths, int? bodyFormat = null, bool html = false,
        TimeSpan? heldFor = null)
    {
        LiveStoreWriteGuard.Assert(smtpAddress, StoreWriteKind.Send, nameof(SendSelfMail));
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Test mail subject must carry the {SubjectTag} tag (S3).", nameof(subject));
        }

        // Where mail reaches the internet (the Exchange VM's test account), the one address this sends to
        // must be the hub's, and the subject must carry the run's marker as well as the tag (2026-10-08).
        LiveRecipientGuard.Assert(new[] { smtpAddress }, nameof(SendSelfMail));
        RefuseUnmarkedSubject(subject, nameof(SendSelfMail));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? mail = null;
            dynamic? session = null;
            dynamic? accounts = null;
            try
            {
                session = app.Session;
                accounts = session.Accounts;
                object? sendingAccount = FindAccountBySmtp(accounts, smtpAddress);
                if (sendingAccount == null)
                {
                    throw new InvalidOperationException(
                        "Test-hub account not found in the profile; refusing to send from any other account (D20).");
                }

                try
                {
                    mail = app.CreateItem(0); // olMailItem
                    mail.Subject = subject;
                    if (html)
                    {
                        mail.HTMLBody = body;
                    }

                    if (bodyFormat != null)
                    {
                        mail.BodyFormat = bodyFormat.Value;
                    }

                    if (!html)
                    {
                        mail.Body = body;
                    }

                    mail.To = smtpAddress;
                    if (heldFor != null)
                    {
                        mail.DeferredDeliveryTime = DateTime.Now + heldFor.Value; // Outlook reads it as the machine's own time
                    }

                    if (attachmentPaths != null && attachmentPaths.Count > 0)
                    {
                        dynamic attachments = mail.Attachments;
                        try
                        {
                            foreach (string attachmentPath in attachmentPaths)
                            {
                                // Attachments.Add hands back the Attachment it made: released
                                // here, never by the garbage collector after the mail was sent.
                                object? added = attachments.Add(attachmentPath);
                                Release(added);
                            }
                        }
                        finally
                        {
                            Release(attachments);
                        }
                    }

                    // D20/v3.MD section 3: SendUsingAccount takes the Account OBJECT and
                    // must be set BEFORE Send. ⚠ Phase-4 live finding: it is a
                    // PROPERTYPUTREF property - a plain dynamic assignment SILENTLY
                    // NO-OPS (the Phase-2/3 seeds actually went out from the DEFAULT
                    // account because of this). Invoke the putref accessor explicitly,
                    // then HARD-VERIFY the identity before sending: a mismatch aborts
                    // the send instead of violating the hub-only grant.
                    ((object)mail).GetType().InvokeMember(
                        "SendUsingAccount",
                        System.Reflection.BindingFlags.PutRefDispProperty
                            | System.Reflection.BindingFlags.Public
                            | System.Reflection.BindingFlags.Instance,
                        null,
                        (object)mail,
                        new[] { sendingAccount });

                    string? effectiveSender = null;
                    dynamic? sendUsing = null;
                    try
                    {
                        sendUsing = mail.SendUsingAccount;
                        effectiveSender = sendUsing != null ? (string?)sendUsing.SmtpAddress : null;
                    }
                    finally
                    {
                        Release(sendUsing);
                    }

                    if (!string.Equals(effectiveSender, smtpAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidOperationException(
                            "SendUsingAccount did not stick (would send from the default account) - refusing to send (D20).");
                    }

                    mail.Send();

                    // Send() only QUEUES the mail. A user-driven Outlook flushes the
                    // Outbox on its own schedule, but an Outlook the tests started
                    // themselves (D17, headless) may sit on it indefinitely - the seed
                    // then never arrives, the arrival wait times out, and the artifact
                    // outlives its cleanup in the Outbox (observed on a full-suite run
                    // whose Outlook had exited beforehand). Ask for delivery explicitly;
                    // best-effort, because a profile can refuse it and the wait loop
                    // remains the authority either way.
                    try
                    {
                        session!.SendAndReceive(false);
                    }
                    catch (COMException)
                    {
                    }
                    catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                    {
                    }
                }
                finally
                {
                    Release(sendingAccount);
                }

                // Wall clock ON PURPOSE: every caller turns this into a sweep window base
                // compared against the DateReceived that Outlook stamps on the arriving
                // copy, so it has to be real calendar time rather than a monotonic reading.
                // The durations the live tier MEASURES are on LiveWaitBudget instead.
                return DateTime.UtcNow;
            }
            finally
            {
                Release(mail);
                Release(accounts);
                Release(session);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Where <see cref="LiveRunItemCheck.Current"/> is armed - the Exchange VM's test account - refuses a
    /// subject that does not carry this run's marker beside the tag: an item without it is one no sweep of
    /// this run, and no later run's leftover sweep, may take back. Elsewhere it returns.
    /// </summary>
    private static void RefuseUnmarkedSubject(string subject, string operation)
    {
        string? refusal = LiveRunItemCheck.Current?.RefusalForNewSubject(subject, operation);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }

    /// <summary>
    /// Deletes every item in the store's default sweep folders (Drafts, Inbox, Sent
    /// Items, Deleted Items - hub archive coverage via
    /// <see cref="HubSweepFolderIdsWithArchive"/>) whose subject contains BOTH the tag
    /// and <paramref name="uniqueMarker"/> (S3: only artifacts this run created). Two
    /// passes: Delete() moves to Deleted Items, the final pass on folder 3 removes
    /// them for good. Returns the total deleted.
    /// </summary>
    public static int DeleteTaggedArtifacts(string storeDisplayName, string uniqueMarker, int[]? folderIds = null)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(DeleteTaggedArtifacts));
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe delete filter (S3).", nameof(uniqueMarker));
        }

        bool isHub = LiveStoreWriteGuard.Allowlist.IsHub(storeDisplayName);
        if (isHub)
        {
            LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Contact, nameof(DeleteTaggedArtifacts));
        }

        IReadOnlyList<int> folders = FoldersToSweep(folderIds, isHub);
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            int deleted = 0;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                dynamic? store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Test-hub store not found for cleanup.");
                try
                {
                    foreach (int folderId in folders)
                    {
                        if (folderId != ContactsFolderId && folderId != CalendarFolderId)
                        {
                            deleted += DeleteMatchingInFolder((object)ns, store, folderId, uniqueMarker);
                        }

                        if (isHub && folderId is ContactsFolderId or CalendarFolderId or DeletedItemsFolderId)
                        {
                            deleted += DeleteTaggedContacts((object)ns, (object)store, folderId, uniqueMarker);
                        }
                    }
                }
                finally
                {
                    Release(store);
                }

                return deleted;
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
    /// Cleanup for artifacts of a SELF-SEND round trip (D20): the Inbox and Sent
    /// copies of a just-sent mail materialize asynchronously and can arrive AFTER a
    /// one-shot cleanup pass (live-observed: an Inbox copy appeared after delete +
    /// count both reported zero). Loops delete+count until the count stays zero for
    /// <paramref name="stableFor"/>, throwing when <paramref name="window"/> expires.
    /// Returns the total number of artifacts deleted.
    /// </summary>
    public static int DeleteTaggedArtifactsUntilStableZero(
        string storeDisplayName,
        string uniqueMarker,
        TimeSpan? window = null,
        TimeSpan? stableFor = null,
        int[]? folderIds = null)
    {
        TimeSpan totalWindow = window ?? TimeSpan.FromSeconds(120);
        TimeSpan requiredStable = stableFor ?? TimeSpan.FromSeconds(10);
        // Monotonic on both counters: this loop decides when a mailbox is CLEAN, and a
        // forwards clock jump would end it with tagged items still in a real mailbox while
        // a backwards one would keep deleting for as long as the jump lasted.
        LiveWaitBudget wait = LiveWaitBudget.Of(totalWindow);
        TimeSpan? zeroSince = null;
        int totalDeleted = 0;
        while (wait.HasTimeLeft)
        {
            int remaining = CountTaggedArtifacts(storeDisplayName, uniqueMarker, folderIds);
            if (remaining > 0)
            {
                totalDeleted += DeleteTaggedArtifacts(storeDisplayName, uniqueMarker, folderIds);
                zeroSince = null;
                continue;
            }

            zeroSince ??= wait.Elapsed;
            if (wait.Elapsed - zeroSince.Value >= requiredStable)
            {
                return totalDeleted;
            }

            Thread.Sleep(2000);
        }

        throw new TimeoutException(
            "Tagged artifacts kept (re)appearing for the whole cleanup window - manual check required (S3).");
    }

    /// <summary>
    /// Final post-test zero check for suites that SELF-SEND. <see
    /// cref="DeleteTaggedArtifactsUntilStableZero"/> returns once the count has held at
    /// zero for its stability window, but a Sent-Items or Inbox copy can still surface
    /// LATER than that under load (Phase-4 fact 6 / soak fix 15 - live-observed twice
    /// again during soak-fix batch A, where two suites of the same collection each found
    /// exactly one straggler seconds after a stable zero). A straggler is therefore
    /// PURGED once more - S3-legal, it matches tag AND this run's marker - and only what
    /// survives that second purge is reported. Returns the final count (assert it is 0)
    /// and sets <paramref name="stragglersPurged"/> for the test's log line, so a genuine
    /// leak still fails loudly while the documented lag does not.
    /// </summary>
    public static int CountTaggedArtifactsAfterPurgingStragglers(
        string storeDisplayName,
        string uniqueMarker,
        int[]? folderIds,
        out int stragglersPurged)
    {
        stragglersPurged = 0;
        int count = CountTaggedArtifacts(storeDisplayName, uniqueMarker, folderIds);
        if (count == 0)
        {
            return 0;
        }

        stragglersPurged = count;
        DeleteTaggedArtifactsUntilStableZero(storeDisplayName, uniqueMarker, folderIds: folderIds);
        return CountTaggedArtifacts(storeDisplayName, uniqueMarker, folderIds);
    }

    /// <summary>
    /// Deletes ONE item by EntryID from the given store, refusing unless its subject -
    /// or for a contact another of its texts (<see cref="TagTexts"/>) -
    /// carries BOTH the tag and <paramref name="uniqueMarker"/> (the S3 double-match:
    /// created-this-run id AND tag). Delete() moves it to the store's Deleted Items;
    /// call <see cref="DeleteTaggedArtifacts"/> (or rely on the caller's final cleanup)
    /// for the purge pass. Returns true when the item was found and deleted.
    /// </summary>
    public static bool DeleteItemByEntryId(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(DeleteItemByEntryId));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe delete filter (S3).", nameof(uniqueMarker));
        }

        // In the ledger before the delete (question 9 (a)): if Outlook crashes before the delete lands, the sweep at the run's
        // end still looks the item up by this EntryID.
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(DeleteItemByEntryId));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for EntryID delete.");
                string storeId = (string)store.StoreID;
                try
                {
                    item = ns.GetItemFromID(entryIdHex, storeId);
                }
                catch (COMException)
                {
                    return false; // already gone
                }

                string? subject = TagCarrier((object)item);
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to delete: the item's subject does not carry both the test tag and this run's marker (S3).");
                }

                item.Delete();
                return true;
            }
            finally
            {
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// THE ONE WRITE A BYSTANDER EVER GETS (Q138, Q219): purges the leftover the maintainer confirmed by its EntryID from
    /// <paramref name="store"/>'s Deleted Items - the Exchange VM's bystander - and nothing else. It does not ask
    /// <see cref="LiveStoreWriteGuard"/>, which refuses every bystander and must go on doing so; its gate is
    /// <see cref="ConfirmedLeftover.RefusalFor"/> - the Exchange VM's test-account profile, the one declared
    /// bystander, never the hub - and its selection is the item's EntryID AND its subject, both exactly
    /// (<see cref="ConfirmedLeftover.IsTheItem"/>). The purge itself is <see cref="PurgeFromDeletedItems"/>, the one
    /// the test account's trial runs too (<see cref="PurgeTaggedItemFromDeletedItems"/>). Only once the item reads back
    /// gone is the removal recorded (<see cref="ConfirmedRemovals"/>), under the id the census knows it by.
    /// <para>
    /// <b>Why a purge from Deleted Items, measured 2026-11-18.</b> Run 10 moved the item there from Sent Items, where
    /// it was confirmed, and called Delete() on the copy the move handed back: that returned without error and did not
    /// purge it - Deleted Items still held a row with its subject. The sweep of a run's own items purges from Deleted
    /// Items every day, with items it takes from the folder itself; the purge does the same, opening the item afresh
    /// from the folder's table.
    /// </para>
    /// <para>
    /// <b>Two EntryIDs, measured 2026-11-18.</b> For a cached Exchange store a folder table's EntryID column hands
    /// out a 24-byte SHORT-TERM id, valid for the running Outlook's session, while the item itself answers with its
    /// 70-byte long-term one - the form the maintainer confirmed. So the pin is checked against the long-term id the
    /// opened item gives, and the removal is recorded under the table's id, the one the count tripwire's census knows
    /// the item by.
    /// </para>
    /// <para>
    /// Run it again and it reads, finds nothing and writes nothing. Content-free: nothing of any other item is printed
    /// or returned - counts only.
    /// </para>
    /// </summary>
    /// <param name="settings">This run's settings: the profile, the bystander and the hub.</param>
    /// <param name="store">The store to purge it from - the one declared bystander.</param>
    /// <param name="leftover">The confirmed item: <see cref="ConfirmedLeftover.Q138"/>.</param>
    /// <returns>What was done and what was read back.</returns>
    public static DeletedItemsPurge RemoveConfirmedLeftover(LiveTestSettings settings, string store, ConfirmedLeftover leftover)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(leftover);
        string? refusal = leftover.RefusalFor(settings.MachineProfile, settings.BystanderStoreDisplayNames, settings.TestHubStoreDisplayName, store);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? storeObject = null;
            object? deletedItems = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                storeObject = FindStore(stores, store)
                    ?? throw new InvalidOperationException("The bystander store is not in the running profile; nothing was removed.");
                string storeId = (string)storeObject.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)storeObject, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The bystander's Deleted Items could not be opened; nothing was removed.");
                }

                (DeletedItemsPurge purge, string? tableEntryId) = PurgeFromDeletedItems((object)ns, storeId, deletedItems!, leftover);
                if (purge.Purged && purge.Gone && tableEntryId != null)
                {
                    // Under the id the census knows it by: the table's, in this Outlook session.
                    ConfirmedRemovals.Record(new ConfirmedRemoval(store, tableEntryId));
                }

                return purge;
            }
            finally
            {
                Release(deletedItems);
                Release(storeObject);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// THE PURGE (Q219 (a)): the item <paramref name="pin"/> names - its long-term EntryID AND its exact subject - taken
    /// out of <paramref name="deletedItems"/> for good, and nothing else. It has no gate of its own: each of its two callers
    /// has its own, the confirmed leftover's (<see cref="RemoveConfirmedLeftover"/>) and the write guard's for the test
    /// account (<see cref="PurgeTaggedItemFromDeletedItems"/>).
    /// <para>
    /// In order: the folder's tagged rows are read (the tag restriction narrows them), each row's item opened for its
    /// long-term EntryID, and each judged by it and its subject; exactly one must be the item, or nothing is written.
    /// The folder's items are counted. The item is opened AFRESH from its row - never a copy a move handed back, whose
    /// Delete() did not purge it in run 10 - judged again, its parent proven to be this folder, and deleted. Then the
    /// rows and the count are read again (<see cref="DeletedItemsPurge.ReadsGone"/>).
    /// </para>
    /// </summary>
    /// <returns>What it did, and the table's id for the item, or null when it purged nothing.</returns>
    private static (DeletedItemsPurge Purge, string? TableEntryId) PurgeFromDeletedItems(object session, string storeId, object deletedItems, ConfirmedLeftover pin)
    {
        dynamic? item = null;
        dynamic? parent = null;
        try
        {
            string folderId = (string)((dynamic)deletedItems).EntryID;
            List<TaggedRow> rows = ReadTaggedRowsWithLongTermIds(session, storeId, deletedItems);
            ConfirmedLeftoverSelection selection = pin.Select(rows.Select(r => (r.LongTermEntryId, r.Subject)));
            if (selection.Outcome == ConfirmedLeftoverOutcome.Ambiguous)
            {
                throw new InvalidOperationException(
                    "More than one row of Deleted Items reads as the pinned item, which one EntryID cannot be; nothing was purged.");
            }

            if (selection.Outcome == ConfirmedLeftoverOutcome.NotPresent)
            {
                int rowsNow = rows.Count(r => string.Equals(r.Subject, pin.Subject, StringComparison.Ordinal));
                bool goneAlready = DeletedItemsPurge.ReadsGone(false, selection.Outcome, rowsNow, -1, -1);
                return (new DeletedItemsPurge(Present: false, Purged: false, goneAlready, selection.OtherTagged, rowsNow, -1, -1), null);
            }

            string tableEntryId = rows.First(r => SameEntryId(r.LongTermEntryId, selection.EntryId)).TableEntryId!;
            int itemsBefore = CountItems(deletedItems);
            item = ((dynamic)session).GetItemFromID(tableEntryId, storeId);
            string? openedEntryId = TryRead<string>(() => (string?)item.EntryID);
            string? openedSubject = TryRead<string>(() => (string?)item.Subject);
            if (!pin.IsTheItem(openedEntryId, openedSubject))
            {
                throw new InvalidOperationException(
                    "The item opened from its row is not the pinned item (its EntryID or subject differs); nothing was purged.");
            }

            parent = item.Parent;
            string? parentId = TryRead<string>(() => (string?)parent.EntryID);
            if (!SameEntryId(parentId, folderId))
            {
                throw new InvalidOperationException("The pinned item is not in Deleted Items; nothing was purged.");
            }

            item.Delete();
            Release(parent);
            parent = null;
            Release(item);
            item = null;

            List<TaggedRow> rowsAfter = ReadTaggedRowsWithLongTermIds(session, storeId, deletedItems);
            ConfirmedLeftoverSelection after = pin.Select(rowsAfter.Select(r => (r.LongTermEntryId, r.Subject)));
            int rowsWithSubject = rowsAfter.Count(r => string.Equals(r.Subject, pin.Subject, StringComparison.Ordinal));
            int itemsAfter = CountItems(deletedItems);
            bool gone = DeletedItemsPurge.ReadsGone(true, after.Outcome, rowsWithSubject, itemsBefore, itemsAfter);
            return (new DeletedItemsPurge(Present: true, Purged: true, gone, after.OtherTagged, rowsWithSubject, itemsBefore, itemsAfter), tableEntryId);
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>
    /// THE PURGE TRIAL, its first half (Q219 (a)): moves one item of this run to its store's Deleted Items, as run 10
    /// moved the bystander's leftover there, and reads back the moved copy's EntryID and the long-term EntryIDs of the
    /// rows of Deleted Items that carry its subject. With <paramref name="deleteReturnedCopy"/> it first calls Delete() on
    /// the copy the move handed back, as run 10 did - which did not purge the leftover - so that the trial says whether
    /// the test account does the same. Refuses unless the store is granted moves and deletes (the hub) and the item
    /// carries the tag and <paramref name="uniqueMarker"/> (S3).
    /// </summary>
    public static DeletedItemsMove MoveTaggedItemToDeletedItems(string storeDisplayName, string entryIdHex, string uniqueMarker, bool deleteReturnedCopy)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(MoveTaggedItemToDeletedItems));
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(MoveTaggedItemToDeletedItems));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe move filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(MoveTaggedItemToDeletedItems));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            object? deletedItems = null;
            dynamic? item = null;
            dynamic? moved = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the move to Deleted Items.");
                string storeId = (string)store.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)store, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The store's Deleted Items could not be opened; nothing was moved.");
                }

                item = ns.GetItemFromID(entryIdHex, storeId);
                string? subject = TryRead<string>(() => (string?)item.Subject);
                if (!CarriesSubjectTag(subject) || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to move: the item's subject does not carry both the test tag and this run's marker (S3).");
                }

                moved = item.Move((object)deletedItems!);
                string? movedEntryId = TryRead<string>(() => (string?)moved.EntryID);
                LiveArtifactLedger.Record(storeDisplayName, movedEntryId, uniqueMarker, nameof(MoveTaggedItemToDeletedItems));
                if (deleteReturnedCopy)
                {
                    moved.Delete();
                }

                List<string?> idsThere = ReadTaggedRowsWithLongTermIds((object)ns, storeId, deletedItems!)
                    .Where(r => string.Equals(r.Subject, subject, StringComparison.Ordinal))
                    .Select(r => r.LongTermEntryId)
                    .ToList();
                return new DeletedItemsMove(movedEntryId, idsThere);
            }
            finally
            {
                Release(moved);
                Release(item);
                Release(deletedItems);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// THE PURGE TRIAL, its second half (Q219 (a)): the purge the confirmed leftover takes
    /// (<see cref="PurgeFromDeletedItems"/>), on an item of this run in the store's Deleted Items, pinned as the leftover
    /// is - its long-term EntryID AND its exact subject. Refuses unless the store is granted deletes (the hub) and the
    /// pin's subject carries the tag and <paramref name="uniqueMarker"/> (S3). Records no removal: the store is the hub.
    /// </summary>
    public static DeletedItemsPurge PurgeTaggedItemFromDeletedItems(string storeDisplayName, string uniqueMarker, ConfirmedLeftover pin)
    {
        ArgumentNullException.ThrowIfNull(pin);
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(PurgeTaggedItemFromDeletedItems));
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe purge filter (S3).", nameof(uniqueMarker));
        }

        if (!CarriesSubjectTag(pin.Subject) || !pin.Subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Refusing to purge: the pin's subject does not carry both the test tag and this run's marker (S3).");
        }

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            object? deletedItems = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the purge from Deleted Items.");
                string storeId = (string)store.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)store, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The store's Deleted Items could not be opened; nothing was purged.");
                }

                return PurgeFromDeletedItems((object)ns, storeId, deletedItems!, pin).Purge;
            }
            finally
            {
                Release(deletedItems);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// A folder's rows whose subject carries the live-tier tag, as EntryID and subject - read through a table,
    /// so that no item is opened. The server-side restriction only narrows the rows; every caller judges each
    /// row itself, ordinally. Throws when the table cannot be read: "could not look" is never "empty".
    /// </summary>
    private static List<(string? EntryId, string? Subject)> ReadTaggedRows(object folder)
    {
        dynamic? table = null;
        dynamic? columns = null;
        List<(string? EntryId, string? Subject)> rows = new();
        try
        {
            table = ((dynamic)folder).GetTable("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + LiveArtifactSweep.TagText + "%'");
            columns = table.Columns;
            int entryIdAt = -1;
            int subjectAt = -1;
            int columnCount = (int)columns.Count;
            for (int i = 1; i <= columnCount; i++)
            {
                dynamic? column = null;
                try
                {
                    column = columns[i];
                    string? name = (string?)column.Name;
                    if (string.Equals(name, "EntryID", StringComparison.OrdinalIgnoreCase))
                    {
                        entryIdAt = i - 1;
                    }
                    else if (string.Equals(name, "Subject", StringComparison.OrdinalIgnoreCase))
                    {
                        subjectAt = i - 1;
                    }
                }
                finally
                {
                    Release(column);
                }
            }

            if (entryIdAt < 0 || subjectAt < 0)
            {
                throw new InvalidOperationException("The folder's table has no EntryID or no Subject column; nothing can be judged by them.");
            }

            while (!(bool)table.EndOfTable)
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    object[] values = (object[])row.GetValues();
                    string? entryId = entryIdAt < values.Length ? values[entryIdAt] as string : null;
                    string? subject = subjectAt < values.Length ? values[subjectAt] as string : null;
                    rows.Add((entryId, subject));
                }
                finally
                {
                    Release(row);
                }
            }

            return rows;
        }
        finally
        {
            Release(columns);
            Release(table);
        }
    }

    /// <summary>
    /// A folder's tagged rows, each with the long-term EntryID its item answers with - the table's own id is a
    /// short-term one on a cached Exchange store. Each item is opened only to read that id, and released.
    /// Read-only. A row whose item cannot be opened keeps a null long-term id, which matches no pin.
    /// </summary>
    private static List<TaggedRow> ReadTaggedRowsWithLongTermIds(object session, string storeId, object folder)
    {
        List<TaggedRow> rows = new();
        foreach ((string? tableId, string? subject) in ReadTaggedRows(folder))
        {
            string? longTerm = null;
            if (!string.IsNullOrWhiteSpace(tableId))
            {
                dynamic? opened = null;
                try
                {
                    opened = ((dynamic)session).GetItemFromID(tableId, storeId);
                    longTerm = TryRead<string>(() => (string?)opened.EntryID);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    longTerm = null;
                }
                finally
                {
                    Release(opened);
                }
            }

            rows.Add(new TaggedRow(tableId, longTerm, subject));
        }

        return rows;
    }

    /// <summary>One tagged row: the table's id, the item's long-term id, and the subject.</summary>
    private sealed record TaggedRow(string? TableEntryId, string? LongTermEntryId, string? Subject);

    /// <summary>How many items a folder holds, all of them. Read-only.</summary>
    private static int CountItems(object folder)
    {
        dynamic? items = null;
        try
        {
            items = ((dynamic)folder).Items;
            return (int)items.Count;
        }
        finally
        {
            Release(items);
        }
    }

    /// <summary>Two EntryIDs read from Outlook, compared as the hex they are.</summary>
    private static bool SameEntryId(string? left, string? right)
    {
        return !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right)
            && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Appends text to the BODY of one draft this run created (Phase-5 negative test:
    /// a modified draft must no longer fit its send confirm code). Refuses unless the
    /// item's subject carries BOTH the tag and <paramref name="uniqueMarker"/> (S3
    /// double-match - only artifacts of this run are ever touched) and the item is
    /// still unsent. Saves the draft after the change.
    /// </summary>
    public static void AppendToDraftBody(string storeDisplayName, string entryIdHex, string uniqueMarker, string textToAppend)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(AppendToDraftBody));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe modify filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(AppendToDraftBody));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            RefuseSentItem(item);
            item.Body = (string)item.Body + textToAppend;
            item.Save();
            return true;
        });
    }

    /// <summary>
    /// Replaces the raw <c>HTMLBody</c> of one draft this run created. Exists for exactly
    /// one purpose (D47): seeding a draft in the LEGACY shape - a signature image left as
    /// a <c>file:///</c> LINK rather than an embedded <c>cid:</c> resource - so the
    /// update path's rescue of such a draft can be proven rather than assumed. Same S3
    /// double-match guard as <see cref="AppendToDraftBody"/>: tag AND this run's marker,
    /// and the item must still be unsent.
    /// </summary>
    public static void SetDraftHtmlBody(string storeDisplayName, string entryIdHex, string uniqueMarker, string html)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SetDraftHtmlBody));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe modify filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SetDraftHtmlBody));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            RefuseSentItem(item);
            item.HTMLBody = html;
            item.Save();
            return true;
        });
    }

    /// <summary>
    /// Gives one mail this run received what a self-mail does not have and a search looks in: a category, a flag with a title
    /// of its own, and in From another name than its sender's, as a mail sent on somebody's behalf has. The same S3
    /// double-match guard as <see cref="AppendToDraftBody"/>. Returns whether Outlook took the name; the rest has to succeed.
    /// </summary>
    public static bool LabelTaggedMail(
        string storeDisplayName, string entryIdHex, string uniqueMarker, string category, string toDoTitle, string fromName)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(LabelTaggedMail));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe modify filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(LabelTaggedMail));
        return ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            const string FromNameProperty = "http://schemas.microsoft.com/mapi/proptag/0x0042001F"; // PR_SENT_REPRESENTING_NAME
            bool taken = false;
            dynamic? accessor = null;
            try
            {
                accessor = item.PropertyAccessor;
                accessor.SetProperty(FromNameProperty, fromName);
                item.Save();
                taken = string.Equals((string?)accessor.GetProperty(FromNameProperty), fromName, StringComparison.Ordinal);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // Outlook need not let anybody write who a received mail is from.
            }
            finally
            {
                Release(accessor);
            }

            // Last, so that an index that holds the category holds the name as well.
            item.Categories = category;
            item.MarkAsTask(4); // olMarkNoDate
            item.TaskSubject = toDoTitle;
            item.Save();
            return taken;
        });
    }

    private static void RefuseSentItem(dynamic item)
    {
        if ((bool)item.Sent)
        {
            throw new InvalidOperationException("Refusing to modify: the item is not an unsent draft.");
        }
    }

    /// <summary>
    /// Opens one item by its EntryID and hands it to <paramref name="change"/>, but only when its subject carries BOTH the tag
    /// and <paramref name="uniqueMarker"/> (S3 double-match: only artifacts of this run are ever touched). The caller asserts the
    /// write guard, checks the marker and records the item before it comes here.
    /// </summary>
    private static T ChangeTaggedItem<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<dynamic, T> change)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the change of an item.");
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);

                string? subject = null;
                try
                {
                    subject = (string?)item.Subject;
                }
                catch (COMException)
                {
                }

                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to modify: the item's subject does not carry both the test tag and this run's marker (S3).");
                }

                return (T)change(item);
            }
            finally
            {
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY and content-free: every store entry of the profile with the mailbox it is, and every account
    /// with the store entry it delivers to (<see cref="LiveMailboxIdentity"/>). The mailbox is the store's
    /// <c>PR_STORE_RECORD_KEY</c>; no item, folder or address is read - <c>Account.DisplayName</c>, not
    /// <c>SmtpAddress</c>, so the Object Model Guard has nothing to ask about.
    /// </summary>
    public static MailboxIdentityReading ReadMailboxIdentities()
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? accounts = null;
            List<MailboxStoreEntry> storeList = new();
            List<MailboxAccountEntry> accountList = new();
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;

                // Through the store walker every walk shares (question 243). A store that will not open still
                // fails this reading, as its unguarded fetch did: it is the identity proof's input, and a store
                // it cannot see is not one it may vouch for.
                foreach (StoreSlot slot in StoreWalker.Walk((object)stores))
                {
                    if (!slot.Opened)
                    {
                        throw new InvalidOperationException(
                            "Store " + slot.Position + " of the profile would not open (" + slot.OpenFailure + "), so the mailbox identity cannot be read.");
                    }

                    dynamic store = slot.Store!;
                    string name = (string?)store.DisplayName ?? string.Empty;
                    int? type = null;
                    bool? cached = null;
                    try { type = (int)store.ExchangeStoreType; } catch (COMException) { } catch (RuntimeBinderException) { }
                    try { cached = (bool)store.IsCachedExchange; } catch (COMException) { } catch (RuntimeBinderException) { }
                    storeList.Add(new MailboxStoreEntry(name, type, cached, ReadHexProperty(store, StoreRecordKeyTag)));
                }

                accounts = ns.Accounts;
                int accountCount = (int)accounts.Count;
                for (int i = 1; i <= accountCount; i++)
                {
                    dynamic? account = null;
                    dynamic? delivery = null;
                    try
                    {
                        account = accounts.Item(i);
                        string name = (string?)account.DisplayName ?? string.Empty;
                        string? deliveryName = null;
                        string? deliveryKey = null;
                        try
                        {
                            delivery = account.DeliveryStore;
                            if (delivery != null)
                            {
                                deliveryName = (string?)delivery.DisplayName;
                                deliveryKey = ReadHexProperty(delivery, StoreRecordKeyTag);
                            }
                        }
                        catch (COMException) { }
                        catch (RuntimeBinderException) { }

                        accountList.Add(new MailboxAccountEntry(name, deliveryName, deliveryKey));
                    }
                    finally
                    {
                        Release(delivery);
                        Release(account);
                    }
                }

                return new MailboxIdentityReading(storeList, accountList);
            }
            finally
            {
                Release(accounts);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>What a MAPI session of this process opens a store with (<see cref="MapiMailbox"/>): the profile Outlook runs on and the store's id.</summary>
    public static (string Profile, byte[] StoreId) ReadStoreAddress(string storeDisplayName)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for its address.");
                return ((string)ns.CurrentProfileName, Convert.FromHexString((string)store.StoreID));
            }
            finally
            {
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>A binary MAPI property of a store, in upper-case hex, or null when it cannot be read.</summary>
    private static string? ReadHexProperty(dynamic store, string tag)
    {
        return (object?)ReadProperty(store, tag) switch
        {
            byte[] bytes when bytes.Length > 0 => Convert.ToHexString(bytes),
            string text when text.Length > 0 => text.ToUpperInvariant(),
            _ => null,
        };
    }

    /// <summary>A MAPI property of a store or a folder, or null when it has none or it cannot be read.</summary>
    private static object? ReadProperty(dynamic owner, string tag)
    {
        dynamic? accessor = null;
        try
        {
            accessor = owner.PropertyAccessor;
            return accessor.GetProperty(tag);
        }
        catch (COMException)
        {
            return null;
        }
        catch (RuntimeBinderException)
        {
            return null;
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>
    /// Counts items whose subject contains <paramref name="subjectFragment"/> across
    /// the store's default folders (default set: Drafts, Inbox, Sent Items, Deleted
    /// Items; hub archive coverage via <see cref="HubSweepFolderIdsWithArchive"/>) -
    /// the post-suite artifact sweep (S3). Read-only; output is a count
    /// (content-free, S4). Uses Folder.GetTable with a DASL LIKE restriction, falling
    /// back to Items.Restrict; throws when a folder cannot be counted at all.
    /// </summary>
    public static int CountTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        RequireTagFragment(subjectFragment, "sweep");
        bool isHub = LiveStoreWriteGuard.Allowlist.IsHub(storeDisplayName);
        IReadOnlyList<int> folders = FoldersToSweep(folderIds, isHub);
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            int total = 0;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for artifact sweep.");
                foreach (int folderId in folders)
                {
                    if (folderId != ContactsFolderId && folderId != CalendarFolderId)
                    {
                        total += CountMatchingInFolder((object)ns, store, folderId, subjectFragment);
                    }

                    if (isHub && folderId is ContactsFolderId or CalendarFolderId or DeletedItemsFolderId)
                    {
                        total += CountTaggedContacts((object)ns, (object)store, folderId, subjectFragment);
                    }
                }

                return total;
            }
            finally
            {
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// One default folder's share of the zero-artifact proof. The folder is looked up WITHOUT
    /// creating it (Q84, <see cref="ResolveWithoutCreating"/>): a folder the store does not have
    /// holds no artifact, so it counts 0. A folder that could not be looked in THROWS instead - this
    /// count is what proves a run left nothing behind, and reading "could not look" as "empty" would
    /// let it prove that falsely. An Exchange store is asked for such a folder once more: there
    /// "not found" is the answer for a folder the mailbox does not have, and any other failure is one
    /// to throw. Until 2026-12-28 an Exchange folder that would not open counted 0.
    /// </summary>
    internal static int CountMatchingInFolder(object session, dynamic store, int folderId, string subjectFragment)
    {
        dynamic? folder = null;
        dynamic? table = null;
        dynamic? items = null;
        dynamic? restricted = null;
        string filter = "@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + subjectFragment + "%'";
        try
        {
            OutlookComSession.DefaultFolderResolution resolution =
                ResolveWithoutCreating(session, (object)store, folderId, out object? resolved, out bool exchangeStore);
            if (resolution == OutlookComSession.DefaultFolderResolution.Absent)
            {
                return 0; // store without that default folder
            }

            if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
            {
                if (!exchangeStore)
                {
                    throw new InvalidOperationException(DescribeUnprovenFolder(folderId));
                }

                try
                {
                    resolved = store.GetDefaultFolder(folderId);
                }
                catch (Exception ex) when (SpecialFolders.IsMapiNotFound(ex))
                {
                    return 0;
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    throw new InvalidOperationException(
                        "Default folder " + folderId.ToString(CultureInfo.InvariantCulture) + " of the swept Exchange store would not open, asked twice ("
                        + ComObjects.DescribeFailure(ex) + "), so zero artifacts is not proven there.", ex);
                }

                if (resolved == null)
                {
                    return 0;
                }
            }

            folder = resolved!;

            try
            {
                table = folder.GetTable(filter);
                int count = 0;
                while (!(bool)table.EndOfTable)
                {
                    dynamic? row = null;
                    try
                    {
                        row = table.GetNextRow();
                        count++;
                    }
                    finally
                    {
                        Release(row);
                    }
                }

                return count;
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                // Fall back to Items.Restrict below.
            }

            items = folder.Items;
            restricted = items.Restrict(filter);
            return (int)restricted.Count;
        }
        finally
        {
            Release(restricted);
            Release(items);
            Release(table);
            Release(folder);
        }
    }

    /// <summary>PR_CREATION_TIME by its tag: a Table gives a date it is asked for this way in UTC, never in the machine's zone.</summary>
    private const string CreationTimeUtcColumn = "http://schemas.microsoft.com/mapi/proptag/0x30070040";

    /// <summary>PR_LAST_MODIFICATION_TIME by its tag, in UTC the same way.</summary>
    private const string LastModificationTimeUtcColumn = "http://schemas.microsoft.com/mapi/proptag/0x30080040";

    /// <summary>
    /// THE CENSUS BEFORE THE SWEEP (stream K2; the coordinator's design of 2026-12-16, point 6): for each sweep folder
    /// of <paramref name="storeDisplayName"/>, how many items it holds, how many of them carry
    /// <paramref name="subjectFragment"/> by an ordinal look at every subject, how many the sweep's own LIKE restriction
    /// finds (<see cref="CountMatchingInFolder"/>), and when the oldest and newest tagged item were made and the newest
    /// last changed, in UTC. Two hunts that crashed Outlook on 2026-12-15 left the sweep fewer tagged items than their
    /// legs had made: a restriction finding fewer than the ordinal look would be a sweep that misses saved items, and
    /// the times say which of a leg's drafts the store still held. Read-only, one line a folder with the larger of its two
    /// tagged counts, counts and times only: no subject is kept past its look or written (S4).
    /// </summary>
    public static IReadOnlyList<(string Text, int Tagged)> CensusTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        RequireTagFragment(subjectFragment, "census");
        IReadOnlyList<int> folders = FoldersToSweep(folderIds, LiveStoreWriteGuard.Allowlist.IsHub(storeDisplayName));
        return RunSta<IReadOnlyList<(string Text, int Tagged)>>(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            List<(string Text, int Tagged)> lines = new();
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the census.");
                foreach (int folderId in folders)
                {
                    lines.Add(CensusOfFolder((object)ns, store, folderId, subjectFragment));
                }

                return lines;
            }
            finally
            {
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>One folder's census line (<see cref="CensusTaggedArtifacts"/>): looked up without creating it, as the sweep does.</summary>
    private static (string Text, int Tagged) CensusOfFolder(object session, dynamic store, int folderId, string subjectFragment)
    {
        string name = "folder " + folderId.ToString(CultureInfo.InvariantCulture);
        dynamic? folder = null;
        dynamic? table = null;
        dynamic? columns = null;
        try
        {
            OutlookComSession.DefaultFolderResolution resolution = ResolveWithoutCreating(session, (object)store, folderId, out object? resolved, out _);
            if (resolution == OutlookComSession.DefaultFolderResolution.Absent)
            {
                return (name + ": not in the store", 0);
            }

            if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
            {
                return (name + ": would not open", 0);
            }

            folder = resolved!;
            table = folder.GetTable();
            columns = table.Columns;
            columns.RemoveAll();
            foreach (string column in new[] { "Subject", CreationTimeUtcColumn, LastModificationTimeUtcColumn })
            {
                // Each Column Add returns is a COM object of its own, released at once.
                object? added = null;
                try
                {
                    added = columns.Add(column);
                }
                finally
                {
                    Release(added);
                }
            }

            int total = 0;
            int tagged = 0;
            DateTime? oldest = null;
            DateTime? newest = null;
            DateTime? lastChanged = null;
            while (!(bool)table.EndOfTable)
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    total++;
                    object?[] values = (object?[])row.GetValues();
                    if (values.Length < 3 || values[0] is not string subject || !subject.Contains(subjectFragment, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    tagged++;
                    if (values[1] is DateTime made)
                    {
                        oldest = oldest == null || made < oldest ? made : oldest;
                        newest = newest == null || made > newest ? made : newest;
                    }

                    if (values[2] is DateTime changed)
                    {
                        lastChanged = lastChanged == null || changed > lastChanged ? changed : lastChanged;
                    }
                }
                finally
                {
                    Release(row);
                }
            }

            int restricted = CountMatchingInFolder(session, store, folderId, subjectFragment);
            string times = tagged == 0
                ? string.Empty
                : "; tagged made " + Utc(oldest) + " to " + Utc(newest) + ", the newest change " + Utc(lastChanged);
            return (name + ": " + total.ToString(CultureInfo.InvariantCulture) + " item(s), " + tagged.ToString(CultureInfo.InvariantCulture)
                + " tagged by an ordinal look at each subject, " + restricted.ToString(CultureInfo.InvariantCulture) + " by the sweep's restriction" + times,
                Math.Max(tagged, restricted));
        }
        finally
        {
            Release(columns);
            Release(table);
            Release(folder);
        }

        static string Utc(DateTime? value) =>
            value == null ? "(none)" : DateTime.SpecifyKind(value.Value, DateTimeKind.Utc).ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// What the one mail in a store's Outbox with exactly <paramref name="subject"/>, a mail of this suite, gives itself: its
    /// conversation's ID and its whole text; null where the mail is not there. Read-only, but it opens the mail, so only for one
    /// the test takes back.
    /// </summary>
    public static (string? ConversationId, string? Text)? OpenInTheOutbox(string storeDisplayName, string subject)
    {
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Only a mail that carries the {SubjectTag} tag is opened in the Outbox.", nameof(subject));
        }

        return InTheOutboxOf<(string?, string?)?>(storeDisplayName, (ns, store, folder) =>
        {
            if (RowInTheOutbox(folder, subject).EntryId is not string entryId)
            {
                return null;
            }

            dynamic? mail = null;
            try
            {
                mail = ns.GetItemFromID(entryId, (string)store.StoreID);
                return ((string?)mail.ConversationID, (string?)mail.Body);
            }
            finally
            {
                Release((object?)mail);
            }
        });
    }

    /// <summary>
    /// What Outlook answers a list of the store's Outbox with each of <paramref name="columns"/> by itself, and with all of them
    /// together: what is wrong with it, or null where it gives the row of the one mail with exactly <paramref name="subject"/>.
    /// Opens no mail. A column that Outlook refuses takes the whole list with it.
    /// </summary>
    public static IReadOnlyList<(string Columns, string? Wrong)> TheListOfTheOutbox(string storeDisplayName, string subject, IReadOnlyList<string> columns)
    {
        return InTheOutboxOf<IReadOnlyList<(string, string?)>>(storeDisplayName, (_, _, folder) =>
        {
            List<(string, string?)> lists = new() { ("the ID and the subject alone", Wrong(RowInTheOutbox(folder, subject))) };
            lists.AddRange(columns.Select(column => (column, Wrong(RowInTheOutbox(folder, subject, column)))));
            lists.Add(("all of them together", Wrong(RowInTheOutbox(folder, subject, columns.ToArray()))));
            return lists;
        });

        static string? Wrong((string? Refused, string? EntryId) row) => row.Refused ?? (row.EntryId == null ? "the mail is not in it" : null);
    }

    /// <summary>
    /// The row of the one mail with exactly this subject in a list of the folder with <paramref name="columns"/>: the failure where
    /// Outlook refuses such a list or its rows, and the mail's id, null where it is not in it.
    /// </summary>
    private static (string? Refused, string? EntryId) RowInTheOutbox(object folder, string subject, params string[] columns)
    {
        dynamic? table = null;
        dynamic? given = null;
        try
        {
            table = ((dynamic)folder).GetTable();
            given = table.Columns;
            given.RemoveAll();
            foreach (string column in new[] { "EntryID", "Subject" }.Concat(columns.Where(c => c is not ("EntryID" or "Subject"))))
            {
                Release((object?)given.Add(column));
            }

            while (!(bool)table.EndOfTable)
            {
                dynamic? row = null;
                try
                {
                    row = table.GetNextRow();
                    object?[] values = (object?[])row.GetValues();
                    if (values[0] is string entryId && string.Equals(values[1] as string, subject, StringComparison.Ordinal))
                    {
                        return (null, entryId);
                    }
                }
                finally
                {
                    Release((object?)row);
                }
            }

            return (null, null);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return ($"{ex.GetType().Name} 0x{ex.HResult:X8}", null);
        }
        finally
        {
            Release((object?)given);
            Release((object?)table);
        }
    }

    /// <summary>Hands the session, the store and its Outbox, never made by asking for it, to <paramref name="read"/>.</summary>
    private static T InTheOutboxOf<T>(string storeDisplayName, Func<dynamic, dynamic, object, T> read)
    {
        return RunSta(() =>
        {
            const int Outbox = 4; // olFolderOutbox
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            object? folder = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName) ?? throw new InvalidOperationException("Store not found for the read of its Outbox.");
                if (ResolveWithoutCreating((object)ns, (object)store, Outbox, out folder, out _) != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException(DescribeUnprovenFolder(Outbox));
                }

                return read(ns, store, folder!);
            }
            finally
            {
                Release(folder);
                Release((object?)store);
                Release((object?)stores);
                Release((object?)ns);
                Release((object?)app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY: the ids and names of a mailbox's default folders as Outlook gives them, by Outlook's numbers. One the mailbox does not
    /// have is not there, and none is made.
    /// </summary>
    public static IReadOnlyDictionary<int, (string Id, string Name)> DefaultFoldersOf(string storeEntryId, IReadOnlyList<int> folderIds)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            object? store = null;
            Dictionary<int, (string Id, string Name)> found = new();
            try
            {
                ns = app.GetNamespace("MAPI");
                store = ns.GetStoreFromID(storeEntryId);
                foreach (int id in folderIds)
                {
                    if (ResolveWithoutCreating((object)ns, store!, id, out object? folder, out _) == OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        found.Add(id, ((string)((dynamic)folder!).EntryID, (string)((dynamic)folder!).Name));
                        Release(folder);
                    }
                }

                return found;
            }
            finally
            {
                Release(store);
                Release((object?)ns);
                Release((object?)app);
            }
        });
    }

    /// <summary>
    /// The one check a sweep's or a census's subject fragment passes: long enough to mean something, and free of the
    /// quote and the wildcard a DASL LIKE restriction would read as its own.
    /// </summary>
    private static void RequireTagFragment(string subjectFragment, string purpose)
    {
        if (string.IsNullOrWhiteSpace(subjectFragment) || subjectFragment.Length < 8)
        {
            throw new ArgumentException("Fragment too weak for a meaningful " + purpose + ".", nameof(subjectFragment));
        }

        if (subjectFragment.Contains('\'', StringComparison.Ordinal) || subjectFragment.Contains('%', StringComparison.Ordinal))
        {
            throw new ArgumentException("Fragment must not contain quote/wildcard characters.", nameof(subjectFragment));
        }
    }

    /// <summary>The default folders the whole-store census and an item's whereabouts name by number: the sweep's own and Junk Email.</summary>
    private static readonly int[] NamedDefaultFolderIds = { 16, 6, 5, 4, 20, 19, 21, 22, 10, 9, 3, 23 };

    /// <summary>
    /// THE WHOLE STORE, LOOKED AT (stream K2, question 7 (a), point 6): every folder of
    /// <paramref name="storeDisplayName"/> from its root, sweep folder or not, and how many of its items carry
    /// <paramref name="subjectFragment"/> by an ordinal look at every subject. Three crashes on one guest on 2026-12-16
    /// left the census of the sweep folders without the run's source just after the teardown had deleted it by its
    /// EntryID; a tagged item in a folder the sweep does not cover is one the sweep misses. A line names each folder that
    /// holds a tagged item - a default folder by its number, any other by its depth and default item type - and the last
    /// line counts the store: folders, items, tagged items and those outside <see cref="SweepFolderIds"/>. Read-only,
    /// counts only: no subject is kept past its look or written (S4).
    /// </summary>
    public static (IReadOnlyList<string> Lines, int Tagged, int TaggedOutsideTheSweep) CensusTaggedArtifactsInWholeStore(string storeDisplayName, string subjectFragment)
    {
        RequireTagFragment(subjectFragment, "census");
        return RunSta<(IReadOnlyList<string>, int, int)>(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? root = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the whole-store census.");
                Dictionary<string, int> named = DefaultFolderNumbers((object)ns, store);
                root = store.GetRootFolder();
                WholeStoreTally tally = new();
                List<string> lines = new();
                CensusOfSubtree(root, 0, named, false, subjectFragment, tally, lines);
                lines.Add("the whole store: " + tally.Folders.ToString(CultureInfo.InvariantCulture) + " folder(s), "
                    + tally.Items.ToString(CultureInfo.InvariantCulture) + " item(s), " + tally.Tagged.ToString(CultureInfo.InvariantCulture)
                    + " tagged by an ordinal look at each subject, " + tally.TaggedOutsideTheSweep.ToString(CultureInfo.InvariantCulture)
                    + " of them outside the sweep's folders"
                    + (tally.Unreadable > 0 ? "; " + tally.Unreadable.ToString(CultureInfo.InvariantCulture) + " folder(s) would not open" : string.Empty));
                return (lines, tally.Tagged, tally.TaggedOutsideTheSweep);
            }
            finally
            {
                Release(root);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>The running count of <see cref="CensusTaggedArtifactsInWholeStore"/>.</summary>
    private sealed class WholeStoreTally
    {
        public int Folders { get; set; }

        public int Items { get; set; }

        public int Tagged { get; set; }

        public int TaggedOutsideTheSweep { get; set; }

        public int Unreadable { get; set; }
    }

    /// <summary>One folder of the whole-store census, and every folder beneath it to a depth of 32.</summary>
    private static void CensusOfSubtree(dynamic folder, int depth, Dictionary<string, int> named, bool sweptAbove, string subjectFragment, WholeStoreTally tally, List<string> lines)
    {
        if (depth > 32)
        {
            return;
        }

        dynamic? table = null;
        dynamic? columns = null;
        dynamic? children = null;
        try
        {
            tally.Folders++;
            string? entryId = null;
            int itemType = -1;
            try
            {
                entryId = (string?)folder.EntryID;
                itemType = (int)folder.DefaultItemType;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
            }

            int total = 0;
            int tagged = 0;
            try
            {
                table = folder.GetTable();
                columns = table.Columns;
                columns.RemoveAll();
                object? added = null;
                try
                {
                    added = columns.Add("Subject");
                }
                finally
                {
                    Release(added);
                }

                while (!(bool)table.EndOfTable)
                {
                    dynamic? row = null;
                    try
                    {
                        row = table.GetNextRow();
                        total++;
                        object?[] values = (object?[])row.GetValues();
                        if (values.Length >= 1 && values[0] is string subject && subject.Contains(subjectFragment, StringComparison.Ordinal))
                        {
                            tagged++;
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
                tally.Unreadable++;
            }

            tally.Items += total;
            tally.Tagged += tagged;
            int number = 0;
            bool isNamed = entryId != null && named.TryGetValue(entryId, out number);
            bool swept = sweptAbove || (isNamed && Array.IndexOf(SweepFolderIds, number) >= 0);
            bool sweptBeneath = sweptAbove || (isNamed && number is ContactsFolderId or CalendarFolderId);
            if (!swept)
            {
                tally.TaggedOutsideTheSweep += tagged;
            }

            if (tagged > 0)
            {
                string where = isNamed
                    ? "folder " + number.ToString(CultureInfo.InvariantCulture)
                    : "a folder at depth " + depth.ToString(CultureInfo.InvariantCulture) + " holding item type " + itemType.ToString(CultureInfo.InvariantCulture);
                lines.Add(where + ": " + total.ToString(CultureInfo.InvariantCulture) + " item(s), " + tagged.ToString(CultureInfo.InvariantCulture)
                    + " tagged" + (swept ? string.Empty : " - OUTSIDE THE SWEEP'S FOLDERS"));
            }

            children = folder.Folders;
            int count = (int)children.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? child = null;
                try
                {
                    child = children[i];
                    CensusOfSubtree(child, depth + 1, named, sweptBeneath, subjectFragment, tally, lines);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    tally.Unreadable++;
                }
                finally
                {
                    Release(child);
                }
            }
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            tally.Unreadable++;
        }
        finally
        {
            Release(children);
            Release(columns);
            Release(table);
        }
    }

    /// <summary>
    /// The EntryIDs of <paramref name="store"/>'s default folders that <see cref="NamedDefaultFolderIds"/> lists, each to
    /// its number - resolved without creating any (Q84).
    /// </summary>
    private static Dictionary<string, int> DefaultFolderNumbers(object session, dynamic store)
    {
        Dictionary<string, int> named = new(StringComparer.OrdinalIgnoreCase);
        foreach (int folderId in NamedDefaultFolderIds)
        {
            object? folder = null;
            try
            {
                if (ResolveWithoutCreating(session, (object)store, folderId, out folder, out _) == OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    named[(string)((dynamic)folder!).EntryID] = folderId;
                }
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
            }
            finally
            {
                Release(folder);
            }
        }

        return named;
    }

    /// <summary>
    /// READ-ONLY, for the teardown after a crash (stream K2, question 7 (a), point 6): where the item with
    /// <paramref name="entryIdHex"/> is in <paramref name="storeDisplayName"/> (<see cref="WhereAreItems"/>).
    /// </summary>
    public static string WhereIsItem(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return WhereAreItems(storeDisplayName, new[] { entryIdHex }, uniqueMarker)[0];
    }

    /// <summary>
    /// READ-ONLY, for the teardown after a crash (stream K2, question 7 (a), point 6): where each item with an EntryID
    /// in <paramref name="entryIdsHex"/> is in <paramref name="storeDisplayName"/> - not found, in one of its default
    /// folders by number, or in another folder - and whether its subject carries <paramref name="uniqueMarker"/>, in the
    /// order given, through one session. An item is opened by its EntryID, so it is found wherever the store holds it,
    /// whether or not its folder's table lists it - which the census and the sweep both read. No subject is written (S4).
    /// </summary>
    public static IReadOnlyList<string> WhereAreItems(string storeDisplayName, IReadOnlyList<string> entryIdsHex, string uniqueMarker)
    {
        ArgumentNullException.ThrowIfNull(entryIdsHex);
        return RunSta<IReadOnlyList<string>>(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the items' whereabouts.");
                string storeId = (string)store.StoreID;
                Dictionary<string, int> named = DefaultFolderNumbers((object)ns, store);
                List<string> where = new(entryIdsHex.Count);
                foreach (string entryIdHex in entryIdsHex)
                {
                    where.Add(WhereIs((object)ns, storeId, named, entryIdHex, uniqueMarker));
                }

                return where;
            }
            finally
            {
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary><see cref="WhereAreItems"/> for one item: opened by its EntryID, its folder named by number, the item released.</summary>
    private static string WhereIs(object session, string storeId, Dictionary<string, int> named, string entryIdHex, string uniqueMarker)
    {
        dynamic ns = session;
        dynamic? item = null;
        dynamic? parent = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryIdHex, storeId);
            }
            catch (COMException ex)
            {
                return "not found (0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + ")";
            }

            string? subject = null;
            try
            {
                subject = (string?)item.Subject;
            }
            catch (COMException)
            {
            }

            string marker = subject != null && subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase)
                ? "carrying this run's marker"
                : "NOT carrying this run's marker";
            string? parentId;
            try
            {
                parent = item.Parent;
                parentId = (string?)parent.EntryID;
            }
            catch (COMException ex)
            {
                return "found, its folder not read (0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + "), " + marker;
            }

            string where = parentId != null && named.TryGetValue(parentId, out int number)
                ? "in folder " + number.ToString(CultureInfo.InvariantCulture)
                : "in a folder that is none of the default folders the census names";
            return where + ", " + marker;
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>
    /// The marker a draft saved without one is recorded in the ledger with: this run's, when its subject carries it - every
    /// fixture's marker ends in it (<see cref="LiveRunMarker.ForFixture"/>) - else none, and the ledger does not take it.
    /// </summary>
    private static string? LedgerMarkerOf(string subject)
    {
        return subject.Contains(LiveRunMarker.Current, StringComparison.Ordinal) ? LiveRunMarker.Current : null;
    }

    /// <summary>How many ledger entries one STA call takes, so that a hunt's thousands of drafts stay inside its budget.</summary>
    internal const int LedgerChunk = 400;

    /// <summary>
    /// THE LEDGER PURGE (stream K2, question 9 (a), decided by the coordinator on 2026-12-16): looks each of
    /// <paramref name="entries"/> up by its EntryID in <paramref name="storeDisplayName"/> and, where
    /// <paramref name="mayDelete"/>, removes each one that opens and whose subject carries the tag and a marker it was
    /// recorded with (<see cref="LedgerPurgePlan"/>): one in Deleted Items is deleted there, for good; one anywhere else is
    /// moved to Deleted Items, opened again by the EntryID the move gave - a fresh object, never the copy the move handed
    /// back, whose Delete() purged nothing on the Exchange VM on 2026-11-18 - judged again and deleted. Then each is looked
    /// up again, by both ids. It reaches an item no folder's table lists, which is what it is for: after a crash on
    /// 2026-12-16 the store kept the run's source by its EntryID while no table showed it (runbook 4.15). Counts only, no
    /// EntryID and no subject (S4); a purge that fails is counted and the item left where it is.
    /// </summary>
    public static LedgerSweepTally SweepLedgerEntries(string storeDisplayName, IReadOnlyList<LedgerEntry> entries, bool mayDelete, string stage)
    {
        ArgumentNullException.ThrowIfNull(entries);
        if (entries.Count == 0)
        {
            // Nothing recorded in the store: nothing is looked up, nothing written, so no write is asked of the guard. A
            // store granted drafts and deletes alone - the identity tests' - refused the move asked here before this,
            // and failed every run's proof with nothing recorded in it (2026-12-16, 98cd72b5).
            return new LedgerSweepTally(storeDisplayName, mayDelete, stage);
        }

        // A move is asked of the guard only where the allowlist grants one: the identity tests' store is granted drafts and
        // deletes alone, and an item found outside its Deleted Items is left there and counted (LedgerAction.LeaveForWantOfAMove).
        bool mayMove = mayDelete && LiveStoreWriteGuard.Allowlist.IsAllowed(storeDisplayName, StoreWriteKind.Move);
        if (mayDelete)
        {
            if (mayMove)
            {
                LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(SweepLedgerEntries));
            }

            LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(SweepLedgerEntries));
        }

        LedgerSweepTally tally = new(storeDisplayName, mayDelete, stage);
        for (int start = 0; start < entries.Count; start += LedgerChunk)
        {
            List<LedgerEntry> chunk = entries.Skip(start).Take(LedgerChunk).ToList();
            RunSta<object?>(() =>
            {
                SweepLedgerChunk(storeDisplayName, chunk, mayDelete, mayMove, tally);
                return null;
            });
        }

        return tally;
    }

    /// <summary><see cref="SweepLedgerEntries"/> for one chunk, through one session.</summary>
    private static void SweepLedgerChunk(string storeDisplayName, IReadOnlyList<LedgerEntry> chunk, bool mayDelete, bool mayMove, LedgerSweepTally tally)
    {
        dynamic app = CreateOutlookApplication();
        dynamic? ns = null;
        dynamic? stores = null;
        dynamic? store = null;
        object? deletedItems = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            stores = ns.Stores;
            store = FindStore(stores, storeDisplayName)
                ?? throw new InvalidOperationException("Store not found for the ledger sweep.");
            string storeId = (string)store.StoreID;
            string? deletedItemsId = null;
            if (ResolveWithoutCreating((object)ns, (object)store, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out bool exchangeStore)
                == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                deletedItemsId = TryRead<string>(() => (string?)((dynamic)deletedItems!).EntryID);
            }

            tally.ExchangeStore = exchangeStore;
            foreach (LedgerEntry entry in chunk)
            {
                tally.LookedUp++;
                (LedgerItemReading reading, string? subject) = ReadLedgerItem((object)ns, storeId, entry.EntryId, deletedItemsId);
                if (reading == LedgerItemReading.NotFound)
                {
                    continue;
                }

                tally.Found++;
                LedgerAction action = LedgerPurgePlan.Decide(reading, subject, entry.Markers, mayDelete, mayMove);
                string? movedEntryId = null;
                if (action == LedgerAction.Refuse)
                {
                    tally.Refused++;
                }
                else if (action == LedgerAction.LeaveForWantOfAMove)
                {
                    tally.NotMoved++;
                }
                else if (action is LedgerAction.Delete or LedgerAction.MoveThenDelete)
                {
                    if (deletedItems == null)
                    {
                        // Deleted Items could not be had without asking Outlook to make it: nothing is purged.
                        tally.Errors++;
                    }
                    else
                    {
                        try
                        {
                            PurgeLedgerItem((object)ns, storeId, entry, action, deletedItems, ref movedEntryId);
                        }
                        catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
                        {
                            tally.Errors++;
                        }
                    }
                }

                bool still = OpensByEntryId((object)ns, storeId, entry.EntryId)
                    || (!string.IsNullOrWhiteSpace(movedEntryId) && OpensByEntryId((object)ns, storeId, movedEntryId!));
                if (still)
                {
                    tally.Still++;
                }
                else
                {
                    tally.Removed++;
                }
            }
        }
        finally
        {
            Release(deletedItems);
            Release(store);
            Release(stores);
            Release(ns);
            Release(app);
        }
    }

    /// <summary>Where one ledger item is: not found by its EntryID, in Deleted Items, or elsewhere; and its subject. Read-only.</summary>
    private static (LedgerItemReading Reading, string? Subject) ReadLedgerItem(object session, string storeId, string entryId, string? deletedItemsId)
    {
        dynamic ns = session;
        dynamic? item = null;
        dynamic? parent = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return (LedgerItemReading.NotFound, null);
            }

            string? subject = TagCarrier((object)item);
            string? parentId;
            try
            {
                parent = item.Parent;
                parentId = (string?)parent.EntryID;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                parentId = null;
            }

            return (SameEntryId(parentId, deletedItemsId) ? LedgerItemReading.InDeletedItems : LedgerItemReading.Elsewhere, subject);
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>
    /// One ledger item purged: opened afresh by its EntryID and judged again - what the decision read is not what is
    /// deleted - then deleted where it is in Deleted Items, or moved there, opened afresh by the EntryID the move gave,
    /// judged again and deleted. <paramref name="movedEntryId"/> is set as soon as the move gave one, so that the look-up
    /// after it covers the moved copy even when a later step failed. Throws when the item no longer carries the tag and a
    /// recorded marker; nothing is deleted then.
    /// </summary>
    private static void PurgeLedgerItem(object session, string storeId, LedgerEntry entry, LedgerAction action, object deletedItems, ref string? movedEntryId)
    {
        dynamic ns = session;
        dynamic? item = null;
        dynamic? moved = null;
        dynamic? again = null;
        try
        {
            item = ns.GetItemFromID(entry.EntryId, storeId);
            string? subject = TagCarrier((object)item);
            if (!LedgerPurgePlan.CarriesTagAndARecordedMarker(subject, entry.Markers))
            {
                throw new InvalidOperationException("Refusing the ledger purge: the item no longer carries the tag and a marker it was recorded with (S3).");
            }

            if (action == LedgerAction.Delete)
            {
                item.Delete();
                return;
            }

            moved = item.Move(deletedItems);
            movedEntryId = TryRead<string>(() => (string?)moved.EntryID);
            Release(moved);
            moved = null;
            Release(item);
            item = null;
            if (string.IsNullOrWhiteSpace(movedEntryId))
            {
                return;
            }

            again = ns.GetItemFromID(movedEntryId, storeId);
            string? movedSubject = TagCarrier((object)again);
            if (!LedgerPurgePlan.CarriesTagAndARecordedMarker(movedSubject, entry.Markers))
            {
                throw new InvalidOperationException("Refusing the ledger purge: the moved item does not carry the tag and a marker it was recorded with (S3).");
            }

            again.Delete();
        }
        finally
        {
            Release(again);
            Release(moved);
            Release(item);
        }
    }

    /// <summary>Whether an item opens by <paramref name="entryId"/> in the store. Read-only.</summary>
    private static bool OpensByEntryId(object session, string storeId, string entryId)
    {
        dynamic? item = null;
        try
        {
            item = ((dynamic)session).GetItemFromID(entryId, storeId);
            return true;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return false;
        }
        finally
        {
            Release(item);
        }
    }

    /// <summary>
    /// Read-only: counts folders anywhere in the store whose Name contains
    /// <see cref="TestFolderNamePrefix"/> (ordinal) - the D39 post-suite
    /// zero-test-folders assert.
    /// </summary>
    /// <summary>
    /// Saves a tagged DRAFT carrying <paramref name="attachmentPaths"/> into the given
    /// store's Drafts folder and returns its EntryID.
    /// <para>
    /// Deliberately a draft rather than a self-send: the attachment-recall proof only
    /// needs an indexed item that HOLDS the attachments, and transport adds a dependency
    /// on Outlook actually flushing the Outbox (which a headless instance may not do -
    /// soak fix 15). Drafts are indexed exactly like received mail.
    /// </para>
    /// </summary>
    public static string SaveTaggedDraftWithAttachments(
        string storeDisplayName, string subject, string body, IReadOnlyList<string> attachmentPaths)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveTaggedDraftWithAttachments));
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Test draft subject must carry the {SubjectTag} tag (S3).", nameof(subject));
        }

        RefuseUnmarkedSubject(subject, nameof(SaveTaggedDraftWithAttachments));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the attachment draft.");

                // Per-account filing (Phase-4 footgun): a plain CreateItem draft lands in
                // the DEFAULT store's Drafts.
                drafts = store.GetDefaultFolder(16);
                items = drafts.Items;
                mail = items.Add(0); // olMailItem
                mail.Subject = subject;
                mail.Body = body;

                dynamic attachments = mail.Attachments;
                try
                {
                    foreach (string path in attachmentPaths)
                    {
                        object? added = attachments.Add(path);
                        Release(added);
                    }
                }
                finally
                {
                    Release(attachments);
                }

                mail.Save();
                string entryId = (string)mail.EntryID;
                LiveArtifactLedger.Record(storeDisplayName, entryId, LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithAttachments));
                return entryId;
            }
            finally
            {
                Release(mail);
                Release(items);
                Release(drafts);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary><c>OlAttachmentType.olByValue</c>.</summary>
    private const int OlByValue = 1;

    /// <summary><c>OlAttachmentType.olEmbeddeditem</c>.</summary>
    private const int OlEmbeddedItem = 5;

    /// <summary>
    /// As <see cref="SaveTaggedDraftWithAttachments"/>, with each attachment's NAME chosen by the caller, for
    /// the attachment-name encoding proof (<c>T2/LiveAttachmentNameEncodingTests</c>, carried over from the
    /// Q99 follow-up). Three routes, because Outlook leaves only these open: the FILE's own name (which may
    /// hold <c>%</c> but none of <c>/ \ * ?</c> - no file on disk can), a <c>DisplayName</c> set on the
    /// attachment (anything at all), and an embedded ITEM, which Outlook names after the item's subject.
    /// Writing PR_ATTACH_LONG_FILENAME through the PropertyAccessor is not one of them: measured
    /// 2026-10-03, Outlook refuses it with "does not support this operation" (runbook section 8 item 29).
    /// Every attachment is read back after the one save, so what Outlook KEPT is the record, and a route
    /// Outlook refuses is reported per attachment rather than thrown - that is a measurement too.
    /// <para>
    /// Same rules as its sibling, each refused before Outlook is asked anything
    /// (<see cref="RefuseNamedAttachmentDraft"/>): a draft, in the store's own Drafts, asserted as a
    /// <see cref="StoreWriteKind.Draft"/> write, its subject carrying <see cref="SubjectTag"/> and, where the
    /// run records its items, this run's marker. An embedded item must be this run's own item in the same
    /// store - its subject carrying both <see cref="SubjectTag"/> and <paramref name="uniqueMarker"/>, the S3
    /// double match - or nothing is saved; the copy rides inside the draft and goes with it, and the item
    /// itself stays where it was, for the caller's cleanup and the tagged sweep.
    /// </para>
    /// </summary>
    public static NamedAttachmentDraft SaveTaggedDraftWithNamedAttachments(
        string storeDisplayName,
        string subject,
        string body,
        IReadOnlyList<NamedAttachment> attachments,
        string? uniqueMarker = null)
    {
        string? refusal = RefuseNamedAttachmentDraft(subject, attachments, uniqueMarker);
        if (refusal != null)
        {
            throw new ArgumentException(refusal, nameof(attachments));
        }

        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveTaggedDraftWithNamedAttachments));
        RefuseUnmarkedSubject(subject, nameof(SaveTaggedDraftWithNamedAttachments));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            dynamic? collection = null;
            List<string?> setErrors = new();
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the named-attachment draft.");
                string storeId = (string)store.StoreID;

                // The store's own Drafts: a plain CreateItem draft lands in the DEFAULT store's (Phase-4 footgun).
                drafts = store.GetDefaultFolder(16);
                items = drafts.Items;
                mail = items.Add(0); // olMailItem
                mail.Subject = subject;
                mail.Body = body;

                collection = mail.Attachments;
                foreach (NamedAttachment requested in attachments)
                {
                    dynamic? attachment = null;
                    dynamic? source = null;
                    try
                    {
                        if (requested.EmbeddedEntryId != null)
                        {
                            source = ns.GetItemFromID(requested.EmbeddedEntryId, storeId);
                            string? sourceSubject = (string?)source.Subject;
                            if (!CarriesSubjectTag(sourceSubject) || !sourceSubject.Contains(uniqueMarker!, StringComparison.Ordinal))
                            {
                                throw new InvalidOperationException(
                                    "Refusing to embed an item that is not this run's own tagged item (S3); nothing was saved.");
                            }

                            attachment = collection.Add(source, OlEmbeddedItem);
                        }
                        else
                        {
                            attachment = collection.Add(requested.Path!, OlByValue);
                            if (requested.DisplayName != null)
                            {
                                attachment.DisplayName = requested.DisplayName;
                            }
                        }

                        setErrors.Add(null);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        setErrors.Add(ex.GetType().Name + ": " + ex.Message);
                    }
                    finally
                    {
                        Release(source);
                        Release(attachment);
                    }
                }

                mail.Save();
                string entryId = (string)mail.EntryID;
                LiveArtifactLedger.Record(storeDisplayName, entryId, uniqueMarker ?? LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithNamedAttachments));

                // Read back what Outlook kept, in attachment order.
                List<NamedAttachmentReading> readings = new();
                int count = (int)collection.Count;
                for (int i = 0; i < attachments.Count; i++)
                {
                    string? fileName = null;
                    string? displayName = null;
                    if (i + 1 <= count)
                    {
                        dynamic? attachment = null;
                        try
                        {
                            attachment = collection[i + 1];
                            fileName = (string?)attachment.FileName;
                            displayName = (string?)attachment.DisplayName;
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            setErrors[i] ??= "read back: " + ex.GetType().Name;
                        }
                        finally
                        {
                            Release(attachment);
                        }
                    }

                    readings.Add(new NamedAttachmentReading(attachments[i].Describe(), fileName, displayName, setErrors[i]));
                }

                return new NamedAttachmentDraft(entryId, readings);
            }
            finally
            {
                Release(collection);
                Release(mail);
                Release(items);
                Release(drafts);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Why <see cref="SaveTaggedDraftWithNamedAttachments"/> refuses a request, or null when it may run. Pure,
    /// so T1 drives every branch (<c>T1/AttachmentNameEncodingTests</c>): the subject must carry
    /// <see cref="SubjectTag"/>; every attachment is a file or an embedded item, exactly one of the two, and only
    /// a file takes a display name; and embedding an item needs this run's marker, strong enough for the S3
    /// match, to prove the item is this run's own.
    /// </summary>
    internal static string? RefuseNamedAttachmentDraft(string? subject, IReadOnlyList<NamedAttachment>? attachments, string? uniqueMarker)
    {
        if (!CarriesSubjectTag(subject))
        {
            return "Test draft subject must carry the " + SubjectTag + " tag (S3).";
        }

        if (attachments == null || attachments.Count == 0)
        {
            return "A named-attachment draft needs at least one attachment.";
        }

        foreach (NamedAttachment attachment in attachments)
        {
            if ((attachment.Path == null) == (attachment.EmbeddedEntryId == null))
            {
                return "Each attachment is a file or an embedded item - exactly one of the two.";
            }

            if (attachment.EmbeddedEntryId != null && attachment.DisplayName != null)
            {
                return "An embedded item is named after its subject; only a file takes a display name.";
            }
        }

        if (attachments.Any(a => a.EmbeddedEntryId != null) && (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12))
        {
            return "Embedding an item needs this run's marker, to prove the item is this run's (S3).";
        }

        return null;
    }

    /// <summary>
    /// Creates ONE test folder with an EXACT name - one the product's own <c>move_mail</c> cannot
    /// make - and moves one tagged item of this run into it. For the folder-name encoding proof
    /// (<c>T2/LiveFolderNameEncodingTests</c>): a name holding <c>/</c>, which every product
    /// folder path splits on, so <c>move_mail</c> with <c>create_folder</c> makes two nested
    /// folders instead of one with that name.
    /// <para>
    /// What it may touch, each refused before Outlook is asked anything
    /// (<see cref="RefuseTestFolderFiling"/>): the folder's name must carry
    /// <see cref="TestFolderNamePrefix"/>, so <see cref="DeleteTestFolders"/> removes it; it is
    /// made only INSIDE an existing test folder - every segment of <paramref name="parentPath"/>
    /// carries the prefix, and the parent is looked up without creating anything - so no real
    /// folder ever gains a child; and the item must carry <see cref="SubjectTag"/> and
    /// <paramref name="uniqueMarker"/>, the S3 double match, so the tagged sweep removes it. The
    /// store must be granted folder AND move writes (the hub).
    /// </para>
    /// <para>
    /// Whether Outlook ACCEPTS the name is the measurement, so a refusal is an answer, not a
    /// failure: <see cref="TestFolderFiling.FolderCreated"/> false with Outlook's own message, and
    /// the item left where it was. The name Outlook gave the folder is read back, because it is
    /// the name the index will spell.
    /// </para>
    /// </summary>
    public static TestFolderFiling FileTaggedItemInNewTestFolder(
        string storeDisplayName, string uniqueMarker, string itemEntryId, IReadOnlyList<string> parentPath, string folderName)
    {
        ArgumentNullException.ThrowIfNull(parentPath);
        string? refusal = RefuseTestFolderFiling(folderName, parentPath, uniqueMarker);
        if (refusal != null)
        {
            throw new ArgumentException(refusal, nameof(folderName));
        }

        if (string.IsNullOrWhiteSpace(itemEntryId))
        {
            throw new ArgumentException("EntryID required.", nameof(itemEntryId));
        }

        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(FileTaggedItemInNewTestFolder));
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(FileTaggedItemInNewTestFolder));
        LiveArtifactLedger.Record(storeDisplayName, itemEntryId, uniqueMarker, nameof(FileTaggedItemInNewTestFolder));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? current = null;
            dynamic? folders = null;
            dynamic? created = null;
            dynamic? item = null;
            dynamic? moved = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the test-folder filing.");
                string storeId = (string)store.StoreID;

                // The item first: refuse before anything is created if it is not this run's.
                item = ns.GetItemFromID(itemEntryId, storeId);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.Ordinal))
                {
                    throw new InvalidOperationException(
                        "Refusing to file: the item's subject does not carry both the test tag and this run's marker (S3).");
                }

                // The parent, looked up and never created.
                current = store.GetRootFolder();
                foreach (string segment in parentPath)
                {
                    dynamic? children = null;
                    dynamic? next = null;
                    try
                    {
                        children = current.Folders;
                        next = children[segment];
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        next = null;
                    }
                    finally
                    {
                        Release(children);
                    }

                    if (next == null)
                    {
                        throw new InvalidOperationException(
                            "The parent test folder '" + string.Join("/", parentPath) + "' does not exist; nothing was created.");
                    }

                    Release(current);
                    current = next;
                }

                folders = current.Folders;
                try
                {
                    created = folders.Add(folderName, 6); // olFolderInbox: an IPF.Note (mail) folder
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    return new TestFolderFiling(false, null, null, null, ex.GetType().Name + ": " + ex.Message);
                }

                string actualName = (string)created.Name;
                string folderEntryId = (string)created.EntryID;
                moved = item.Move(created);
                string movedEntryId = (string)moved.EntryID;
                LiveArtifactLedger.Record(storeDisplayName, movedEntryId, uniqueMarker, nameof(FileTaggedItemInNewTestFolder));
                return new TestFolderFiling(true, actualName, folderEntryId, movedEntryId, null);
            }
            finally
            {
                Release(moved);
                Release(item);
                Release(created);
                Release(folders);
                Release(current);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Why <see cref="FileTaggedItemInNewTestFolder"/> refuses a request, or null when it may
    /// run. Pure, so T1 can drive every branch (<c>T1/FolderNameEncodingTests</c>):
    /// the new folder's name and every segment of its parent's path must carry
    /// <see cref="TestFolderNamePrefix"/> - the parent being a test folder is what keeps the new
    /// one out of every real folder - and the marker must be strong enough for the S3 match.
    /// </summary>
    internal static string? RefuseTestFolderFiling(string? folderName, IReadOnlyList<string>? parentPath, string? uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(folderName) || !folderName.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
        {
            return "A test folder's name must carry '" + TestFolderNamePrefix + "', so the test-folder cleanup removes it.";
        }

        if (parentPath == null || parentPath.Count == 0)
        {
            return "A test folder with an exact name is made only inside another test folder, never at a store's top level.";
        }

        foreach (string? segment in parentPath)
        {
            if (string.IsNullOrWhiteSpace(segment) || !segment.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
            {
                return "Every folder on the parent path must be a test folder carrying '" + TestFolderNamePrefix
                    + "' - a real folder never gains a child here.";
            }
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            return "Marker too weak for the S3 cleanup to recognise the item.";
        }

        return null;
    }

    // ------------------------------------------------------------------ folder identity (Q114)

    /// <summary>
    /// The identity candidates read off a FOLDER (Q114, 2026-10-03): every property the MAPI
    /// documentation offers as a folder's id, as the proptag URL <c>PropertyAccessor</c> takes. A
    /// property the store does not keep is recorded as absent, never guessed.
    /// </summary>
    internal static readonly IReadOnlyList<(string Name, string Tag)> FolderIdentityProperties = new[]
    {
        ("PR_ENTRYID", "http://schemas.microsoft.com/mapi/proptag/0x0FFF0102"),
        ("PR_RECORD_KEY", "http://schemas.microsoft.com/mapi/proptag/0x0FF90102"),
        ("PR_SOURCE_KEY", "http://schemas.microsoft.com/mapi/proptag/0x65E00102"),
        ("PR_PARENT_ENTRYID", "http://schemas.microsoft.com/mapi/proptag/0x0E090102"),
        ("PR_PARENT_SOURCE_KEY", "http://schemas.microsoft.com/mapi/proptag/0x65E10102"),
        ("PR_LONGTERM_ENTRYID_FROM_TABLE", "http://schemas.microsoft.com/mapi/proptag/0x66700102"),
        ("PR_STORE_RECORD_KEY", "http://schemas.microsoft.com/mapi/proptag/0x0FFA0102"),
        ("PR_STORE_ENTRYID", "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102"),
    };

    /// <summary>The same for a STORE: what its folders' ids are built from, and what names it.</summary>
    internal static readonly IReadOnlyList<(string Name, string Tag)> StoreIdentityProperties = new[]
    {
        ("PR_ENTRYID", "http://schemas.microsoft.com/mapi/proptag/0x0FFF0102"),
        ("PR_RECORD_KEY", "http://schemas.microsoft.com/mapi/proptag/0x0FF90102"),
        ("PR_STORE_RECORD_KEY", "http://schemas.microsoft.com/mapi/proptag/0x0FFA0102"),
        ("PR_MAPPING_SIGNATURE", "http://schemas.microsoft.com/mapi/proptag/0x0FF80102"),
        ("PR_MDB_PROVIDER", "http://schemas.microsoft.com/mapi/proptag/0x34140102"),
        ("PR_IPM_SUBTREE_ENTRYID", "http://schemas.microsoft.com/mapi/proptag/0x35E00102"),
    };

    /// <summary>
    /// READ-ONLY. What a store is called and what its folders' ids are built from (Q114): its
    /// <c>StoreID</c>, type, file, root folder id and <see cref="StoreIdentityProperties"/>.
    /// </summary>
    public static StoreIdentity ReadStoreIdentity(string storeDisplayName)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? root = null;
            dynamic? accessor = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the identity read.");
                root = store.GetRootFolder();
                accessor = store.PropertyAccessor;
                ReadBinaryProperties((object)accessor, StoreIdentityProperties, out Dictionary<string, string?> values, out Dictionary<string, string> errors);
                return new StoreIdentity(
                    (string)store.StoreID,
                    TryRead(() => (string?)store.FilePath),
                    TryRead(() => (int?)store.ExchangeStoreType),
                    TryRead(() => (bool?)store.IsCachedExchange),
                    (string)root.EntryID,
                    values,
                    errors);
            }
            finally
            {
                Release(accessor);
                Release(root);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. A folder's identity, opened by its id (Q114): its <c>EntryID</c>, <c>StoreID</c>,
    /// name, <c>FolderPath</c>, its parent's id, <see cref="FolderIdentityProperties"/>, and whether
    /// <c>GetFolderFromID</c> also opens it WITHOUT the store id and from the id spelled in lower case
    /// - the two shortcuts a folder-id parameter could lean on. Throws when the id does not open.
    /// </summary>
    public static FolderIdentity ReadFolderIdentity(string storeDisplayName, string folderEntryId)
    {
        if (string.IsNullOrWhiteSpace(folderEntryId))
        {
            throw new ArgumentException("Folder EntryID required.", nameof(folderEntryId));
        }

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? folder = null;
            dynamic? parent = null;
            dynamic? accessor = null;
            dynamic? withoutStore = null;
            dynamic? lowercase = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the identity read.");
                string storeId = (string)store.StoreID;
                folder = ns.GetFolderFromID(folderEntryId, storeId);
                string entryId = (string)folder.EntryID;
                string? parentEntryId = null;
                try
                {
                    parent = folder.Parent;
                    parentEntryId = (string?)parent.EntryID;
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                }

                accessor = folder.PropertyAccessor;
                ReadBinaryProperties((object)accessor, FolderIdentityProperties, out Dictionary<string, string?> values, out Dictionary<string, string> errors);

                bool? opensWithoutStore = null;
                string? withoutStoreError = null;
                try
                {
                    withoutStore = ns.GetFolderFromID(folderEntryId);
                    opensWithoutStore = string.Equals((string)withoutStore.EntryID, entryId, StringComparison.OrdinalIgnoreCase)
                        && string.Equals((string)withoutStore.StoreID, storeId, StringComparison.OrdinalIgnoreCase);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    opensWithoutStore = false;
                    withoutStoreError = ex.GetType().Name + ": " + ex.Message;
                }

                bool? opensLowercase = null;
                try
                {
                    lowercase = ns.GetFolderFromID(folderEntryId.ToLowerInvariant(), storeId);
                    opensLowercase = string.Equals((string)lowercase.EntryID, entryId, StringComparison.OrdinalIgnoreCase);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    opensLowercase = false;
                }

                return new FolderIdentity(
                    entryId,
                    storeId,
                    (string)folder.Name,
                    TryRead(() => (string?)folder.FolderPath) ?? string.Empty,
                    parentEntryId,
                    values,
                    errors,
                    opensWithoutStore,
                    withoutStoreError,
                    opensLowercase);
            }
            finally
            {
                Release(lowercase);
                Release(withoutStore);
                Release(accessor);
                Release(parent);
                Release(folder);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. Whether <paramref name="folderEntryId"/> still opens, and if so where it opens
    /// now: its name and <c>FolderPath</c>, or Outlook's refusal. For an id kept after its folder
    /// was deleted or recreated, where a throwing read would hide the answer.
    /// </summary>
    public static (bool Opens, string? Name, string? FolderPath, string? Error) TryOpenFolder(string storeDisplayName, string folderEntryId)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? folder = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the open.");
                try
                {
                    folder = ns.GetFolderFromID(folderEntryId, (string)store.StoreID);
                    return (true, (string?)folder.Name, TryRead(() => (string?)folder.FolderPath), (string?)null);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    return (false, (string?)null, (string?)null, ex.GetType().Name + ": " + ex.Message);
                }
            }
            finally
            {
                Release(folder);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. The id of the child of <paramref name="parentEntryId"/> named exactly
    /// <paramref name="childName"/> (ordinal), or null when there is none. Nothing is created.
    /// </summary>
    public static string? FindChildFolderEntryId(string storeDisplayName, string parentEntryId, string childName)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? parent = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the child lookup.");
                parent = ns.GetFolderFromID(parentEntryId, (string)store.StoreID);
                return FindChildEntryId((object)parent, childName);
            }
            finally
            {
                Release(parent);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. The id of the store's Deleted Items folder - where a soft-deleted folder goes.
    /// </summary>
    public static string ReadDeletedItemsEntryId(string storeDisplayName)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? deletedItems = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the Deleted Items read.");
                deletedItems = store.GetDefaultFolder(3); // olFolderDeletedItems: every mail store has one
                return (string)deletedItems.EntryID;
            }
            finally
            {
                Release(deletedItems);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. Whether an item's id still opens, and the id of the folder it opens in - for an
    /// item whose FOLDER was renamed or moved, to show whether the item's own id moved with it.
    /// </summary>
    public static (bool Opens, string? ParentEntryId, string? Error) ReadItemParent(string storeDisplayName, string itemEntryId)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            dynamic? parent = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the item read.");
                try
                {
                    item = ns.GetItemFromID(itemEntryId, (string)store.StoreID);
                    parent = item.Parent;
                    return (true, (string?)parent.EntryID, (string?)null);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    return (false, (string?)null, ex.GetType().Name + ": " + ex.Message);
                }
            }
            finally
            {
                Release(parent);
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// READ-ONLY. Up to <paramref name="maxFolders"/> folders of a store, depth first from its root,
    /// each with its id, name, <c>FolderPath</c>, depth, item count and the id of its first item -
    /// for comparing a folder's id with what the search index keeps about the same folder (Q114/Q115).
    /// </summary>
    public static IReadOnlyList<FolderListing> ListFolderIdentities(string storeDisplayName, int maxFolders, int maxDepth)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? root = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the folder listing.");
                root = store.GetRootFolder();
                List<FolderListing> listing = new();
                CollectFolderListing(root, listing, 1, maxFolders, maxDepth);
                return (IReadOnlyList<FolderListing>)listing;
            }
            finally
            {
                Release(root);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        }, TimeSpan.FromMinutes(5));
    }

    /// <summary>
    /// RENAMES one test folder (Q114: does a folder's id survive a rename?). Refused before Outlook
    /// is asked anything unless the new name carries <see cref="TestFolderNamePrefix"/>, and refused
    /// before anything changes unless the folder the id opens carries it too
    /// (<see cref="RefuseTestFolderChange"/>). The store must be granted folder writes (the hub).
    /// Returns the folder's id as read back after the rename, and the name Outlook kept.
    /// </summary>
    public static TestFolderChange RenameTestFolder(string storeDisplayName, string folderEntryId, string newName)
    {
        string? refusal = RefuseTestFolderChange(TestFolderNamePrefix, newName, null);
        if (refusal != null)
        {
            throw new ArgumentException(refusal, nameof(newName));
        }

        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(RenameTestFolder));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? folder = null;
            dynamic? reopened = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the test-folder rename.");
                string storeId = (string)store.StoreID;
                folder = ns.GetFolderFromID(folderEntryId, storeId);
                string? live = RefuseTestFolderChange((string?)folder.Name, newName, null);
                if (live != null)
                {
                    throw new InvalidOperationException(live);
                }

                folder.Name = newName;
                reopened = ns.GetFolderFromID(folderEntryId, storeId);
                return new TestFolderChange(
                    folderEntryId, (string)folder.EntryID, (string)reopened.EntryID, (string)reopened.Name, null);
            }
            finally
            {
                Release(reopened);
                Release(folder);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// MOVES one test folder under another test folder in the same store (Q114: does a folder's
    /// id survive a move within its store?). Both must carry <see cref="TestFolderNamePrefix"/>, as
    /// Outlook names them at the moment of the move (<see cref="RefuseTestFolderChange"/>), so no
    /// real folder gains or loses a child. Returns the id read off the same object after
    /// <c>MoveTo</c> and the id of the folder found by name under the new parent afterwards - the
    /// second is the one that counts, since <c>MoveTo</c> returns nothing.
    /// </summary>
    public static TestFolderChange MoveTestFolder(string storeDisplayName, string folderEntryId, string newParentEntryId)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(MoveTestFolder));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? folder = null;
            dynamic? newParent = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the test-folder move.");
                string storeId = (string)store.StoreID;
                folder = ns.GetFolderFromID(folderEntryId, storeId);
                newParent = ns.GetFolderFromID(newParentEntryId, storeId);
                string name = (string)folder.Name;
                string? live = RefuseTestFolderChange(name, null, (string?)newParent.Name);
                if (live != null)
                {
                    throw new InvalidOperationException(live);
                }

                folder.MoveTo(newParent);
                string? sameObject = TryRead(() => (string?)folder.EntryID);
                string? underNewParent = FindChildEntryId((object)newParent, name);

                // The parent object read before the move can list its children as they were: measured on
                // OutlookAI-Indexed2 (2026-11-17), the moved folder was not among them at once. Read-only:
                // the parent is opened again by its id and looked in again, for at most five seconds.
                for (int attempt = 0; underNewParent == null && attempt < 10; attempt++)
                {
                    Thread.Sleep(500);
                    Release(newParent);
                    newParent = null;
                    newParent = ns.GetFolderFromID(newParentEntryId, storeId);
                    underNewParent = FindChildEntryId((object)newParent, name);
                }

                return new TestFolderChange(folderEntryId, sameObject, underNewParent, name, null);
            }
            finally
            {
                Release(newParent);
                Release(folder);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// SOFT-DELETES one test folder - <c>Folder.Delete</c>, which moves it into the store's Deleted
    /// Items, exactly what pressing Delete on a folder in Outlook does - and returns the id of the
    /// folder found by name under Deleted Items afterwards (Q114: what does a deleted folder's id
    /// open, and is it still the same id?). Refused unless the folder carries
    /// <see cref="TestFolderNamePrefix"/> and holds only tagged items, the S3 rule
    /// <see cref="DeleteTestFolders"/> applies; <see cref="DeleteTestFolders"/> removes it from
    /// Deleted Items afterwards.
    /// </summary>
    public static TestFolderChange SoftDeleteTestFolder(string storeDisplayName, string folderEntryId)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(SoftDeleteTestFolder));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? folder = null;
            dynamic? deletedItems = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the test-folder delete.");
                folder = ns.GetFolderFromID(folderEntryId, (string)store.StoreID);
                string name = (string)folder.Name;
                string? live = RefuseTestFolderChange(name, null, null);
                if (live != null)
                {
                    throw new InvalidOperationException(live);
                }

                EnsureFolderContainsOnlyTaggedItems(folder!);
                folder.Delete();
                deletedItems = store.GetDefaultFolder(3); // olFolderDeletedItems
                return new TestFolderChange(folderEntryId, null, FindChildEntryId((object)deletedItems, name), name, null);
            }
            finally
            {
                Release(deletedItems);
                Release(folder);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Why a test-folder rename, move or delete is refused, or null when it may run. Pure, so T1
    /// drives every branch (<c>T1/FolderIdentityLayoutTests</c>): the folder being changed must be a
    /// test folder by its name as Outlook has it, a new name must keep the prefix so
    /// <see cref="DeleteTestFolders"/> still finds it, and a new parent must be a test folder, so a
    /// real folder never gains a child.
    /// </summary>
    internal static string? RefuseTestFolderChange(string? currentName, string? newName, string? newParentName)
    {
        if (string.IsNullOrWhiteSpace(currentName) || !currentName.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
        {
            return "Only a test folder - a name carrying '" + TestFolderNamePrefix + "' - is renamed, moved or deleted here.";
        }

        if (newName != null && (string.IsNullOrWhiteSpace(newName) || !newName.Contains(TestFolderNamePrefix, StringComparison.Ordinal)))
        {
            return "A test folder's new name must keep '" + TestFolderNamePrefix + "', so the test-folder cleanup still finds it.";
        }

        if (newParentName != null && (string.IsNullOrWhiteSpace(newParentName) || !newParentName.Contains(TestFolderNamePrefix, StringComparison.Ordinal)))
        {
            return "A test folder moves only into another test folder - a real folder never gains a child here.";
        }

        return null;
    }

    private static void ReadBinaryProperties(
        object accessorObject,
        IReadOnlyList<(string Name, string Tag)> properties,
        out Dictionary<string, string?> values,
        out Dictionary<string, string> errors)
    {
        dynamic accessor = accessorObject;
        values = new Dictionary<string, string?>(StringComparer.Ordinal);
        errors = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach ((string name, string tag) in properties)
        {
            try
            {
                object? raw = accessor.GetProperty(tag);
                values[name] = raw is byte[] bytes ? Convert.ToHexString(bytes) : Convert.ToString(raw, CultureInfo.InvariantCulture);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                values[name] = null;
                errors[name] = ex is COMException com
                    ? "0x" + com.HResult.ToString("X8", CultureInfo.InvariantCulture)
                    : ex.GetType().Name;
            }
        }
    }

    private static string? FindChildEntryId(object parentObject, string childName)
    {
        dynamic parent = parentObject;
        dynamic? children = null;
        try
        {
            children = parent.Folders;
            int count = children.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? child = null;
                try
                {
                    child = children[i];
                    if (string.Equals((string?)child.Name, childName, StringComparison.Ordinal))
                    {
                        return (string)child.EntryID;
                    }
                }
                catch (COMException)
                {
                }
                finally
                {
                    Release(child);
                }
            }

            return null;
        }
        finally
        {
            Release(children);
        }
    }

    private static void CollectFolderListing(dynamic folder, List<FolderListing> listing, int depth, int maxFolders, int maxDepth)
    {
        if (depth > maxDepth || listing.Count >= maxFolders)
        {
            return;
        }

        dynamic? children = null;
        try
        {
            children = folder.Folders;
            int count = children.Count;
            for (int i = 1; i <= count && listing.Count < maxFolders; i++)
            {
                dynamic? child = null;
                dynamic? items = null;
                dynamic? first = null;
                try
                {
                    child = children[i];
                    items = child.Items;
                    int itemCount = items.Count;
                    string? firstItemEntryId = null;
                    if (itemCount > 0)
                    {
                        first = items.GetFirst();
                        firstItemEntryId = TryRead(() => (string?)first.EntryID);
                    }

                    listing.Add(new FolderListing(
                        (string)child.EntryID,
                        (string)child.Name,
                        TryRead(() => (string?)child.FolderPath) ?? string.Empty,
                        depth,
                        itemCount,
                        firstItemEntryId));
                    CollectFolderListing(child, listing, depth + 1, maxFolders, maxDepth);
                }
                catch (COMException)
                {
                }
                finally
                {
                    Release(first);
                    Release(items);
                    Release(child);
                }
            }
        }
        finally
        {
            Release(children);
        }
    }

    private static T? TryRead<T>(Func<T?> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return default;
        }
    }

    /// <summary>
    /// READ-ONLY census for the per-store tripwire: store-relative path -&gt; what was in
    /// every MAIL folder of <paramref name="storeDisplayName"/> (mail-typed folders plus
    /// Deleted Items, Outbox and the Sync Issues subtree, which are all mail-typed), every
    /// contacts folder and every calendar. Tasks, notes and the journal are left out: no test
    /// and no tool writes there.
    /// <para>
    /// Contacts folders and calendars are listed whole (<see cref="CaptureContactsOrCalendar"/>).
    /// Every mail folder is COUNTED. Folders within <paramref name="plan"/>'s budget are also
    /// WALKED, so the tripwire can say which items left rather than only how many: a count
    /// cannot tell a deletion from a filing, and cannot see an item removed while another
    /// arrives. The walk is a bulk <c>Folder.GetTable</c> read of four columns - EntryID,
    /// ReceivedTime, Size and Subject - and the subject is projected to a boolean saying
    /// whether it carried <see cref="SubjectTag"/> and then dropped, so no other mailbox's
    /// content is stored or logged (S3/S4).
    /// </para>
    /// <para>
    /// Throws if the store cannot be enumerated - the tripwire is fail-closed. A folder
    /// whose WALK fails or comes back inconsistent degrades to a count, never to nothing, and
    /// so does a folder the identity TIME budget can no longer afford: this call runs under
    /// <see cref="CensusStaBudget"/> precisely so that budget can expire inside it and leave
    /// the counting to finish, instead of the join killing the store's census outright.
    /// </para>
    /// </summary>
    public static IReadOnlyDictionary<string, FolderCensus> CaptureMailFolderCensus(
        string storeDisplayName, CensusIdentityPlan plan)
    {
        ArgumentNullException.ThrowIfNull(plan);
        return RunSta<IReadOnlyDictionary<string, FolderCensus>>(
            () =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? root = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException(
                        "Store not found for the count tripwire: '" + storeDisplayName + "'.");
                root = store.GetRootFolder();

                // Folders the SYSTEM prunes on its own: Deleted Items ages out, JUNK MAIL
                // expires on a server policy nobody here controls, and Outlook writes and
                // removes sync-issue reports whenever it feels like it. A shrink there is
                // not evidence of anything, so the census marks them and the tripwire notes
                // rather than fails them. Junk (23) was missing from this list and cost a
                // false alarm on 2026-08-18: 'Ongewenste e-mail' going 1 -> 0 during a run
                // is junk expiry, not mail loss.
                //
                // Looked up WITHOUT creating them (Q84). This used to ask GetDefaultFolder,
                // which on a PST lacking the folder MAKES it - measured for Junk Email - so
                // the census that exists to prove no store changed added a folder to every
                // bystander PST without one, before its own baseline was taken. A folder the
                // store does not have, or one that cannot be proven to exist without that
                // risk, is simply not marked volatile: a change there fails rather than notes.
                HashSet<string> volatileIds = new(StringComparer.OrdinalIgnoreCase);
                foreach (int volatileFolderId in new[] { 3, 20, 19, 21, 22, 23 })
                {
                    if (ResolveWithoutCreating((object)ns, (object)store, volatileFolderId, out object? volatileFolder, out _)
                        != OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        continue;
                    }

                    try
                    {
                        volatileIds.Add((string)((dynamic)volatileFolder!).EntryID);
                    }
                    catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                    {
                    }
                    finally
                    {
                        Release(volatileFolder);
                    }
                }

                Dictionary<string, FolderCensus> census = new(StringComparer.OrdinalIgnoreCase);
                CollectMailFolderCensus(root, string.Empty, census, 0, volatileIds, false, plan);
                if (census.Count == 0)
                {
                    throw new InvalidOperationException(
                        "The count tripwire found no mail folder in '" + storeDisplayName + "'.");
                }

                return census;
            }
            finally
            {
                Release(root);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        },
            CensusStaBudget);
    }

    internal static void CollectMailFolderCensus(
        dynamic folder,
        string parentPath,
        Dictionary<string, FolderCensus> census,
        int depth,
        HashSet<string> volatileFolderIds,
        bool parentIsVolatile,
        CensusIdentityPlan plan)
    {
        if (depth > 32)
        {
            return;
        }

        dynamic? children = null;
        try
        {
            string name = (string)folder.Name;
            string path = parentPath.Length == 0 ? name : parentPath + "/" + name;
            bool isVolatile = parentIsVolatile;
            if (!isVolatile)
            {
                try
                {
                    isVolatile = volatileFolderIds.Contains((string)folder.EntryID);
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                {
                }
            }

            if (depth > 0)
            {
                CensusFolderKind? kind;
                try
                {
                    kind = KindOfFolder(folder);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    if (!isVolatile && !plan.CountsOnly)
                    {
                        throw new InvalidOperationException(
                            "'" + path + "' did not say what it holds, so a change to its contacts or appointments could go unseen.", ex);
                    }

                    kind = null;
                }

                isVolatile = isVolatile || (kind == CensusFolderKind.Contacts && IsExchangesOwnContactsFolder(folder));
                string key = (isVolatile ? StoreCountTripwire.VolatilePrefix : string.Empty) + path;
                if (kind == CensusFolderKind.Mail)
                {
                    census[key] = CaptureFolder(folder, key, isVolatile, plan);
                }
                else if (kind != null)
                {
                    census[key] = CaptureContactsOrCalendar(folder, key, isVolatile, kind.Value, plan);
                }
            }

            children = folder.Folders;
            int childCount = children.Count;
            for (int i = 1; i <= childCount; i++)
            {
                dynamic child = children[i];
                try
                {
                    CollectMailFolderCensus(
                        child, depth == 0 ? string.Empty : path, census, depth + 1, volatileFolderIds, isVolatile,
                        plan);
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
        }
    }

    /// <summary>
    /// One folder's entry: always the count, plus the item list when <paramref name="plan"/>
    /// can afford it. A list that did not read is read once more: mail that arrived during the
    /// read, or one failed call, is over by then. When that fails too the folder is a count - a
    /// folder the tripwire can only count is still guarded, while a folder it cannot measure at
    /// all would be a hole.
    /// </summary>
    internal static FolderCensus CaptureFolder(dynamic folder, string key, bool isVolatile, CensusIdentityPlan plan)
    {
        plan.NoteFolderMeasured();
        for (bool secondRead = false; ; secondRead = true)
        {
            dynamic? items = null;
            try
            {
                items = folder.Items;
                int count = (int)items.Count;

                // The REASON travels with the count. Without it the verdict over this folder invents
                // one - "folder above the identity budget" - which is the wrong sentence in five of
                // the six cases and points the reader at the wrong number.
                if (!plan.TryIdentify(key, isVolatile, count, out CensusCountReason refused))
                {
                    return FolderCensus.CountOnly(count, refused);
                }

                List<CensusItem>? walked = WalkFolderItems(folder, items, count);
                if (walked != null)
                {
                    plan.Spend(walked.Count);
                    return FolderCensus.WithItems(walked);
                }

                if (secondRead)
                {
                    plan.NoteDegradedToCount();
                    return FolderCensus.CountOnly(count, CensusCountReason.TableUnusable);
                }
            }
            finally
            {
                Release(items);
            }
        }
    }

    /// <summary>
    /// Reads one folder in BULK from its <c>Table</c>, or returns null when the folder
    /// moved under the read (mail arriving mid-census) or the table could not answer what
    /// the census needs. Null means "count this folder instead", never "assume nothing
    /// changed".
    /// <para>
    /// WHY A TABLE. Until 2026-08-20 this walked <c>Items[i]</c> and read four properties
    /// off each item: five cross-process calls per item, up to the 3,000-item store budget,
    /// so 15,000 round trips for one store of one census pass. That is affordable against a
    /// local PST and it is not affordable against an Exchange mailbox, where a shared or
    /// delegate store may not be cached at all and every one of those calls is a server
    /// round trip - it needs only 12 ms per call to exceed the 3-minute STA budget, and on
    /// 2026-08-20 one store did exactly that and refused the whole live tier.
    /// <c>Table.GetArray</c> returns <see cref="CensusTableRowBatch"/> rows of exactly the
    /// columns asked for in ONE call, so the same 3,000 items cost about fifteen.
    /// </para>
    /// <para>
    /// WHY THIS IS NOT THE <c>Items.SetColumns</c> TRAP THIS CODE USED TO AVOID.
    /// <c>SetColumns</c> leaves the ITEM in place and documents that some of its properties
    /// come back empty - so a blank EntryID would read as an item that had vanished, which
    /// is the one wrong answer this guard must never give. A table row is not an item: its
    /// EntryID is a column read straight out of the contents table, and a row that does not
    /// produce one is DETECTED here and abandons the folder to a count. Every other shape
    /// failure is treated the same way, because the alternative to a weaker reading is a
    /// false one.
    /// </para>
    /// <para>
    /// Three independent cross-checks have to agree before a walk is accepted: the table
    /// must hand back exactly as many rows as <c>Items.Count</c> promised, no EntryID may
    /// repeat, and the count must still be the same afterwards. Any disagreement means the
    /// reading spans two moments and is discarded.
    /// </para>
    /// </summary>
    private static List<CensusItem>? WalkFolderItems(dynamic folder, dynamic items, int expectedCount)
    {
        if (expectedCount < 0)
        {
            return null;
        }

        // An empty folder needs no table at all, and there are a lot of them (Outbox, the
        // sync-issue folders, unused subfolders). It still gets the confirmation read: an
        // item arriving into it mid-census makes even "it was empty" a two-moment reading.
        if (expectedCount == 0)
        {
            return ConfirmUnchanged(items, 0) ? new List<CensusItem>() : null;
        }

        dynamic? table = null;
        try
        {
            try
            {
                table = folder.GetTable();
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                return null;
            }

            dynamic t = table!;
            AddCensusColumn(t, CensusTableRow.ReceivedColumnNames);
            AddCensusColumn(t, CensusTableRow.SizeColumnNames);

            CensusColumnMap columns = MapCensusColumns(t);
            if (!columns.IsUsable)
            {
                // The table cannot say when an item arrived, how big it is, or whether it is
                // the suite's own. Identity without those is identity that cannot prove a
                // filing or name an actor, so this folder is recorded as a count instead -
                // the same treatment a folder above the budget gets.
                return null;
            }

            List<CensusItem> walked = new(expectedCount);
            HashSet<string> seen = new(StringComparer.Ordinal);
            while (walked.Count < expectedCount)
            {
                int wanted = Math.Min(CensusTableRowBatch, expectedCount - walked.Count);
                object? batch;
                try
                {
                    batch = t.GetArray(wanted);
                }
                catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
                {
                    return null;
                }

                // Shape is checked rather than assumed, and the check lives in the pure
                // half so a CI test can reach it: no non-live test can execute a single
                // line of this method.
                if (!CensusTableRow.TryReadBlock(batch, wanted, columns.ColumnCount, out Array? rows)
                    || !CensusTableRow.ProjectRows(rows!, columns, walked, seen))
                {
                    return null;
                }
            }

            // The folder promised expectedCount rows and delivered them; if the table still
            // has more, the folder grew while it was being read.
            try
            {
                if (!(bool)t.EndOfTable)
                {
                    return null;
                }
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                return null;
            }

            return ConfirmUnchanged(items, expectedCount) ? walked : null;
        }
        finally
        {
            Release(table);
        }
    }

    /// <summary>
    /// Re-reads the folder's count and says whether it is still what the walk was based on.
    /// A count that moved means the item list is a mix of two moments.
    /// </summary>
    private static bool ConfirmUnchanged(dynamic items, int expectedCount)
    {
        try
        {
            return (int)items.Count == expectedCount;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return false;
        }
    }

    /// <summary>
    /// Adds one census column to a table, trying each accepted spelling in turn. Silent on
    /// failure by design: whether the column actually landed is decided afterwards by
    /// <see cref="MapCensusColumns"/> reading the table back, which is the only answer that
    /// cannot disagree with what the rows contain.
    /// </summary>
    private static void AddCensusColumn(dynamic table, IReadOnlyList<string> spellings)
    {
        foreach (string spelling in spellings)
        {
            dynamic? columns = null;
            object? column = null;
            try
            {
                columns = table.Columns;

                // Columns.Add hands back the Column it made: released here, with its table,
                // never by the garbage collector after the census released the table.
                column = columns!.Add(spelling);
                return;
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
            }
            finally
            {
                Release(column);
                Release(columns);
            }
        }
    }

    /// <summary>
    /// Reads the table's column names ONCE and hands them to the pure mapper. One pass
    /// rather than one lookup per column, because <c>Columns[i].Name</c> is a round trip
    /// and this method is the reason a folder costs a fixed handful of them instead of a
    /// handful per column per row.
    /// </summary>
    private static CensusColumnMap MapCensusColumns(dynamic table)
    {
        dynamic? columns = null;
        try
        {
            columns = table.Columns;
            int count = (int)columns!.Count;
            List<string> names = new(count);
            for (int i = 1; i <= count; i++)
            {
                dynamic? column = null;
                try
                {
                    column = columns[i];
                    names.Add((string)column!.Name);
                }
                finally
                {
                    Release(column);
                }
            }

            return CensusTableRow.MapColumns(names);
        }
        catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
        {
            // An unusable map, which the caller turns into a count-only folder.
            return new CensusColumnMap(-1, -1, -1, -1, 0, null);
        }
        finally
        {
            Release(columns);
        }
    }

    /// <summary>
    /// The store's test folders, counted by what they ask for (<see cref="TestFolderReading"/>). Read-only.
    /// </summary>
    public static TestFolderReading ReadTestFolders(string storeDisplayName)
    {
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? root = null;
            dynamic? deleted = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the test-folder check.");
                root = store.GetRootFolder();
                deleted = store.GetDefaultFolder(3);
                string deletedId = (string)deleted.EntryID;

                List<(string EntryId, string Name, int Depth)> inDeleted = new();
                CollectTestFolders(deleted, inDeleted, 0);
                List<(string EntryId, string Name, int Depth)> all = new();
                int notOpened = CollectTestFolders(root, all, 0);

                HashSet<string> deletedIds = new(inDeleted.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                int wedged = 0;
                int live = 0;
                foreach ((string entryId, string _, int _) in all)
                {
                    dynamic? folder = null;
                    dynamic? folderItems = null;
                    dynamic? subfolders = null;
                    try
                    {
                        folder = ns.GetFolderFromID(entryId);

                        // Each collection is held and released here, never left inline in a chain
                        // for the garbage collector to release after the folder is gone.
                        folderItems = folder.Items;
                        subfolders = folder.Folders;
                        bool empty = (int)folderItems.Count == 0 && (int)subfolders.Count == 0;
                        if (deletedIds.Contains(entryId) && empty)
                        {
                            wedged++;
                        }
                        else
                        {
                            live++;
                        }
                    }
                    catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                    {
                        live++; // Cannot prove it is harmless - treat it as live.
                    }
                    finally
                    {
                        Release(subfolders);
                        Release(folderItems);
                        Release(folder);
                    }
                }

                return new TestFolderReading(live, wedged, notOpened);
            }
            finally
            {
                Release(deleted);
                Release(root);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Deletes every folder in the store whose Name contains
    /// <see cref="TestFolderNamePrefix"/> (ordinal - the S3 discipline for folders;
    /// items inside must all carry the subject tag, otherwise this REFUSES).
    ///
    /// ⚠ Sync-wedge footgun (live-probed 2026-07-26): deleting ITEMS while they sit
    /// INSIDE a folder marks that folder "synchronizing local changes" on this
    /// cached-Exchange store, and a folder in that state cannot be removed from
    /// Deleted Items for the rest of the Outlook session (Folders.Remove throws the
    /// synchronization error; only a restart clears it). Item deletions from
    /// PERMANENT folders (Inbox, Deleted Items) never wedge anything. Therefore:
    /// tagged contents are MOVED OUT to the Inbox first and deleted THERE, the then-
    /// empty folder (move-history only - probe-proven removable) is soft-deleted,
    /// and its Deleted Items copy is hard-removed via Folders.Remove. Passes repeat
    /// until a fresh walk finds ZERO matches (verified); returns deletions performed.
    /// </summary>
    public static int DeleteTestFolders(string storeDisplayName)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(DeleteTestFolders));
        int total = 0;
        for (int pass = 0; pass < 6; pass++)
        {
            int actionsThisPass = RunSta(() =>
            {
                dynamic app = CreateOutlookApplication();
                dynamic? ns = null;
                dynamic? stores = null;
                dynamic? store = null;
                dynamic? root = null;
                try
                {
                    ns = app.GetNamespace("MAPI");
                    stores = ns.Stores;
                    store = FindStore(stores, storeDisplayName)
                        ?? throw new InvalidOperationException("Store not found for test-folder cleanup.");
                    string storeId = (string)store.StoreID;
                    root = store.GetRootFolder();
                    List<(string EntryId, string Name, int Depth)> matches = new();
                    CollectTestFolders(root, matches, 0);

                    int actions = 0;
                    // DEEPEST FIRST: a parent whose test child still exists cannot be
                    // removed, and a parent-first pass would keep rediscovering both
                    // until the retry window ran out (live-bitten by the first nested
                    // test folder, soak fix 15).
                    foreach ((string entryId, string name, int _) in matches.OrderByDescending(m => m.Depth))
                    {
                        if (!name.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
                        {
                            continue; // double-check the guard before any delete
                        }

                        dynamic? folder = null;
                        dynamic? remaining = null;
                        try
                        {
                            folder = ns.GetFolderFromID(entryId, storeId);
                            EnsureFolderContainsOnlyTaggedItems(folder!);
                            EvictTaggedItemsViaInbox(store, folder!); // no in-place deletions (wedge)
                            remaining = folder!.Items;
                            if ((int)remaining.Count == 0)
                            {
                                actions += RemoveEmptyTestFolder(store, folder!, entryId);
                            }
                        }
                        catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
                        {
                            // Already gone, or a transient sync refusal - the next
                            // pass retries against fresh state.
                        }
                        finally
                        {
                            Release(remaining);
                            Release(folder);
                        }
                    }

                    return actions;
                }
                finally
                {
                    Release(root);
                    Release(store);
                    Release(stores);
                    Release(ns);
                    Release(app);
                }
            });

            total += actionsThisPass;
            if (actionsThisPass == 0 && !ReadTestFolders(storeDisplayName).Any)
            {
                return total; // verified clean
            }

            Thread.Sleep(1500); // let the store register moves before the next walk
        }

        TestFolderReading left = ReadTestFolders(storeDisplayName);
        if (left.Standing != 0)
        {
            throw new InvalidOperationException(
                "Test folders kept reappearing for the whole cleanup window - manual check required (S3).");
        }

        if (left.EmptyInDeletedItems > 0)
        {
            // DOCUMENTED OUTLOOK LIMITATION (see this method's remarks): a folder created
            // and removed inside ONE Outlook session can wedge in Deleted Items -
            // Folders.Remove keeps failing with the synchronization error until Outlook
            // restarts. What is left is EMPTY and sits in Deleted Items, so it holds no
            // test artifact and no real mail; failing the suite over it would only teach
            // everyone to ignore the cleanup guard. Reported, and swept at the next run's end.
            Console.WriteLine(
                $"[cleanup] {left.EmptyInDeletedItems} empty test folder(s) wedged in Deleted Items until Outlook restarts "
                + "(documented same-session limitation) - no items involved.");
            return total;
        }

        return total;
    }

    /// <summary>
    /// Moves every item of a to-be-deleted test folder (already verified all-tagged)
    /// to the Inbox - a contact to Contacts, an appointment to the Calendar - and deletes
    /// it THERE - deletions recorded on a permanent folder
    /// never wedge the test folder's own sync state (see DeleteTestFolders remarks).
    /// Per-item tag re-check as the last line of defense.
    /// </summary>
    private static void EvictTaggedItemsViaInbox(dynamic store, dynamic folder)
    {
        dynamic? inbox = null;
        dynamic? items = null;
        try
        {
            inbox = PermanentFolderFor((object)store, (object)folder);
            items = folder.Items;
            int count = items.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic? item = null;
                dynamic? moved = null;
                try
                {
                    item = items[i];
                    if (CarriesSubjectTag(TagCarrier((object)item)))
                    {
                        moved = item.Move(inbox);
                        moved.Delete(); // recorded on the Inbox, purged by the folder-3 sweep pass
                    }
                }
                catch (COMException)
                {
                }
                finally
                {
                    Release(moved);
                    Release(item);
                }
            }
        }
        finally
        {
            Release(items);
            Release(inbox);
        }
    }

    /// <summary>
    /// Removes one EMPTY test folder: under Deleted Items it is hard-removed via
    /// Folders.Remove (index resolved by EntryID); anywhere else it is soft-deleted
    /// (the next pass hard-removes the Deleted Items copy). Returns actions performed.
    /// </summary>
    internal static int RemoveEmptyTestFolder(dynamic store, dynamic folder, string folderEntryId)
    {
        LiveStoreWriteGuard.Assert((string)store.DisplayName, StoreWriteKind.Folder, nameof(RemoveEmptyTestFolder));
        bool underDeletedItems = false;
        dynamic? parent = null;
        dynamic? deletedItems = null;
        try
        {
            deletedItems = store.GetDefaultFolder(3);
            string deletedItemsEntryId = (string)deletedItems.EntryID;
            try
            {
                parent = folder.Parent;
                underDeletedItems = parent != null
                    && string.Equals((string)((dynamic)parent!).EntryID, deletedItemsEntryId, StringComparison.OrdinalIgnoreCase);
            }
            catch (COMException)
            {
            }

            if (!underDeletedItems)
            {
                // Soft: moves it under Deleted Items. On a PST it KEEPS its EntryID there (measured, Q114 -
                // Docs/live-tier-on-the-vm.md section 8 item 31); the next pass finds it by walking anyway.
                folder.Delete();
                return 1;
            }

            dynamic? siblings = null;
            try
            {
                siblings = ((dynamic)parent!).Folders;
                int count = siblings.Count;
                for (int i = count; i >= 1; i--)
                {
                    dynamic? candidate = null;
                    try
                    {
                        candidate = siblings[i];
                        if (string.Equals((string)candidate.EntryID, folderEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            siblings.Remove(i); // hard delete from Deleted Items
                            return 1;
                        }
                    }
                    finally
                    {
                        Release(candidate);
                    }
                }
            }
            finally
            {
                Release(siblings);
            }

            return 0;
        }
        finally
        {
            Release(deletedItems);
            Release(parent);
        }
    }

    /// <summary>
    /// Every folder below <paramref name="folder"/> whose name carries <see cref="TestFolderNamePrefix"/>. Returns how many
    /// places would not open: a test folder behind one of them is not among the matches.
    /// </summary>
    internal static int CollectTestFolders(dynamic folder, List<(string EntryId, string Name, int Depth)> matches, int depth)
    {
        if (depth > 32)
        {
            return 1;
        }

        int notOpened = 0;
        dynamic? children = null;
        try
        {
            children = folder.Folders;
            int count = children.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? child = null;
                try
                {
                    child = children[i];
                    string? name = (string?)child.Name;
                    if (name != null && name.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
                    {
                        matches.Add(((string)child.EntryID, name, depth));
                    }

                    notOpened += CollectTestFolders(child, matches, depth + 1);
                }
                catch (COMException)
                {
                    notOpened++;
                }
                finally
                {
                    Release(child);
                }
            }
        }
        catch (COMException)
        {
            notOpened++;
        }
        finally
        {
            Release(children);
        }

        return notOpened;
    }

    /// <summary>
    /// S3 guard for folder deletion: every item inside a to-be-deleted test folder
    /// must carry the subject tag (folders are only ever deleted with their own test
    /// contents - anything else in there aborts the cleanup loudly).
    /// </summary>
    private static void EnsureFolderContainsOnlyTaggedItems(dynamic folder)
    {
        dynamic? items = null;
        try
        {
            items = folder.Items;
            int count = items.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? item = null;
                try
                {
                    item = items[i];
                    if (!CarriesSubjectTag(TagCarrier((object)item)))
                    {
                        throw new InvalidOperationException(
                            "Refusing to delete test folder: it contains an item without the test tag (S3).");
                    }
                }
                finally
                {
                    Release(item);
                }
            }
        }
        finally
        {
            Release(items);
        }
    }

    internal static dynamic? FindStore(dynamic stores, string storeDisplayName) =>
        OutlookAutomation.FindStore((object)stores, storeDisplayName);

    /// <summary>
    /// One default folder's share of a tagged-artifact purge. The folder is looked up WITHOUT
    /// creating it (Q84, <see cref="ResolveWithoutCreating"/>) - a purge that made a Sync Issues
    /// folder in a store it was cleaning would be a write nobody asked for. A folder the store
    /// does not have, or one that could not be proven to exist, is skipped here; the count that
    /// follows every purge (<see cref="CountMatchingInFolder"/>) is what refuses to call an
    /// unprovable folder empty.
    /// </summary>
    private static int DeleteMatchingInFolder(object session, dynamic store, int folderId, string uniqueMarker)
    {
        dynamic? folder = null;
        dynamic? items = null;
        int deleted = 0;
        try
        {
            if (ResolveWithoutCreating(session, (object)store, folderId, out object? resolved, out _)
                != OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return 0;
            }

            folder = resolved!; // set whenever the resolution is Resolved

            // Cheap pre-check before the full item walk: the item-by-item pass below is
            // the TESTED delete path (double-match on tag AND marker, per S3) and must
            // stay, but walking every item of a folder holding thousands - which the
            // Sync Issues subtree does on a busy store - costs seconds for nothing when
            // the folder holds no artifact at all. GetTable with a DASL restriction
            // answers that in milliseconds.
            if (!FolderMayContain(folder, uniqueMarker))
            {
                return 0;
            }

            items = folder.Items;
            int count = items.Count;
            // Iterate backwards: Delete() reindexes the collection.
            for (int i = count; i >= 1; i--)
            {
                dynamic? item = null;
                try
                {
                    item = items[i];
                    string? subject = null;
                    try
                    {
                        subject = (string?)item.Subject;
                    }
                    catch (COMException)
                    {
                    }

                    if (CarriesSubjectTag(subject)
                        && subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                    {
                        item.Delete();
                        deleted++;
                    }
                }
                catch (COMException)
                {
                    // Undeletable/transient row - leave it; the tag keeps it identifiable.
                }
                finally
                {
                    Release(item);
                }
            }

            return deleted;
        }
        finally
        {
            Release(items);
            Release(folder);
        }
    }

    /// <summary>
    /// True when the folder holds at least one item whose subject carries the marker.
    /// Conservative: any COM failure returns true so the caller still does the full,
    /// tested walk - a cheap optimization must never become a silent skip.
    /// </summary>
    private static bool FolderMayContain(dynamic folder, string uniqueMarker)
    {
        if (uniqueMarker.IndexOf('\'') >= 0 || uniqueMarker.IndexOf('%') >= 0)
        {
            return true; // Not expressible as a DASL literal - walk everything.
        }

        dynamic? table = null;
        try
        {
            table = folder.GetTable("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%" + uniqueMarker + "%'");
            return !(bool)table.EndOfTable;
        }
        catch (COMException)
        {
            return true;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return true;
        }
        finally
        {
            Release(table);
        }
    }

    /// <summary>
    /// A store's default folder, looked up the way the product's read-only paths look one up
    /// (Q84): <see cref="SpecialFolders.Resolve"/>, which never creates it - and Contacts and the
    /// Calendar of a data file, which that one does not find, the way the corpus tool looks them
    /// up (<see cref="CorpusDefaultFolders.Resolve"/>, which hands everything else to it). This file used to ask
    /// <c>Store.GetDefaultFolder</c>, which on a PST that lacks the folder MAKES it - measured on a
    /// test guest for Junk Email (23) and Archive (39) - so the census and the artifact sweeps could
    /// add a folder to a store they only meant to read, a bystander included. An Exchange store is
    /// asked exactly as before; any other store only once the folder is proven to exist.
    /// </summary>
    /// <param name="session">The <c>NameSpace</c> the store belongs to.</param>
    /// <param name="store">The <c>Store</c>.</param>
    /// <param name="olDefaultFolderId">The <c>OlDefaultFolders</c> value.</param>
    /// <param name="folder">The folder when resolved (the caller releases it), else null.</param>
    /// <param name="exchangeStore">True when the store is an Exchange store, whose answers are the old ones.</param>
    private static OutlookComSession.DefaultFolderResolution ResolveWithoutCreating(
        object session, object store, int olDefaultFolderId, out object? folder, out bool exchangeStore)
    {
        string? storeId;
        try
        {
            storeId = (string?)((dynamic)store).StoreID;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            storeId = null;
        }

        ComSpecialFolderStore special = new(store, session, storeId);
        exchangeStore = SpecialFolders.IsExchangeStore(special.ExchangeStoreType);
        return CorpusDefaultFolders.Resolve(special, olDefaultFolderId, out folder);
    }

    /// <summary>Content-free: names the folder id, never the store's content.</summary>
    private static string DescribeUnprovenFolder(int olDefaultFolderId)
    {
        return "Default folder " + olDefaultFolderId.ToString(CultureInfo.InvariantCulture) + " of the swept store could "
            + "not be proven to exist without asking Outlook for it, which on this kind of store would CREATE it (Q84). "
            + "The zero-artifact sweep refuses to call a folder it could not look in empty - the store's PR_VALID_FOLDER_MASK "
            + "or its Inbox designations did not read here, which is what the Q84 guest verification exists to find.";
    }

    /// <summary>
    /// READ-ONLY, for diagnostics: how many Explorers the RUNNING Outlook holds and the folder each
    /// shows - for D49 on Office LTSC 2024, where <c>Explorers.Add</c> on the folder the lifetime pin
    /// shows hands back the pin itself (the D49 probes, 2026-10-03). Never starts an Outlook: with none
    /// running it says so and asks nothing - but it attaches through the class factory, so a caller must
    /// not use it while the Outlook it watches may be exiting. Folder names only (S4); a failure is a
    /// sentence, never an exception.
    /// </summary>
    public static string DescribeExplorers()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return "no OUTLOOK.EXE running - nothing asked";
        }

        try
        {
            return RunSta(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    int count = (int)explorers.Count;
                    List<string> folders = new List<string>(count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic? explorer = null;
                        dynamic? folder = null;
                        try
                        {
                            explorer = explorers.Item(i);
                            folder = explorer.CurrentFolder;
                            folders.Add(folder == null ? "-" : (string)folder.Name);
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            folders.Add("?");
                        }
                        finally
                        {
                            Release(folder);
                            Release(explorer);
                        }
                    }

                    return "explorers=" + count.ToString(CultureInfo.InvariantCulture) + " [" + string.Join(", ", folders) + "]";
                }
                finally
                {
                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception ex)
        {
            return "unreadable (" + ex.GetType().Name + ")";
        }
    }

    /// <summary>
    /// READ-ONLY, for diagnostics: <c>Explorers.Count</c> of the RUNNING Outlook, or null when none is
    /// running or it will not read. Never starts an Outlook, with the same caveat as
    /// <see cref="DescribeExplorers"/>: not while the Outlook it watches may be exiting.
    /// </summary>
    public static int? CountExplorers()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return null;
        }

        try
        {
            return RunSta<int?>(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    return (int)explorers.Count;
                }
                finally
                {
                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// READ-ONLY, for the Q118 pins (<c>T2/LivePinWindowTests</c>): how many Explorers the RUNNING
    /// Outlook holds, whether each one's window is visible (<c>IOleWindow.GetWindow</c>, then
    /// <c>IsWindowVisible</c>), and what <c>ActiveExplorer()</c> returns. Never starts an Outlook: null
    /// when none is running or it will not read - with the same caveat as <see cref="DescribeExplorers"/>:
    /// it attaches through the class factory, so not while the Outlook it watches may be exiting.
    /// Creates nothing and releases every reference it takes.
    /// </summary>
    public static ExplorerWindowReading? ReadExplorerWindows()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return null;
        }

        try
        {
            return RunSta<ExplorerWindowReading?>(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                object? active = null;
                List<object> held = new List<object>();
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    int count = (int)explorers.Count;
                    int visible = 0;
                    int hidden = 0;
                    int unknown = 0;
                    for (int i = 1; i <= count; i++)
                    {
                        object explorer = explorers.Item(i);
                        held.Add(explorer);
                        bool? shown = WindowVisibility(explorer);
                        if (shown == true)
                        {
                            visible++;
                        }
                        else if (shown == false)
                        {
                            hidden++;
                        }
                        else
                        {
                            unknown++;
                        }
                    }

                    active = (object?)app.ActiveExplorer();
                    return new ExplorerWindowReading(count, visible, hidden, unknown, active == null, active == null ? null : WindowVisibility(active));
                }
                finally
                {
                    Release(active);
                    foreach (object explorer in held)
                    {
                        Release(explorer);
                    }

                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>True or false when the Explorer's window could be read, null when it could not.</summary>
    private static bool? WindowVisibility(object explorer)
    {
        if (explorer is not IOleWindowForPins window)
        {
            return null;
        }

        return window.GetWindow(out IntPtr hwnd) == 0 && hwnd != IntPtr.Zero ? NativeWindows.IsWindowVisible(hwnd) : null;
    }

    /// <summary>The OLE window interface every Outlook Explorer implements; the one way from it to its HWND.</summary>
    [ComImport]
    [Guid("00000114-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IOleWindowForPins
    {
        [PreserveSig]
        int GetWindow(out IntPtr phwnd);

        [PreserveSig]
        int ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool fEnterMode);
    }

    /// <summary>
    /// The account of the profile whose SMTP address is <paramref name="smtpAddress"/>, or null. Every other account
    /// the walk touched is released; the one returned is the caller's to release.
    /// </summary>
    private static object? FindAccountBySmtp(dynamic accounts, string smtpAddress)
    {
        int count = accounts.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic account = accounts[i];
            string? accountSmtp = null;
            try
            {
                accountSmtp = (string?)account.SmtpAddress;
            }
            catch (COMException)
            {
            }

            if (string.Equals(accountSmtp, smtpAddress, StringComparison.OrdinalIgnoreCase))
            {
                return account;
            }

            Release(account);
        }

        return null;
    }

    internal static dynamic CreateOutlookApplication() => OutlookAutomation.CreateApplication();

    /// <summary>
    /// Asks Outlook to flush the Outbox and fetch waiting mail, and swallows every refusal.
    /// <para>
    /// Exists so an arrival wait can keep asking. <c>Send()</c> only QUEUES; the single
    /// best-effort call this file already makes right after it is not enough, because
    /// <c>SendAndReceive</c> is documented asynchronous and reports nothing, so it can
    /// complete its fetch before the submission it triggered has been handed over. On a
    /// machine whose transport is a local sink, missing that window means waiting for
    /// Outlook's own send/receive schedule, which is half an hour by default.
    /// </para>
    /// <para>
    /// It creates and releases its own short-lived session, which is what every other
    /// operation in this file does, rather than holding one open across a wait.
    /// </para>
    /// </summary>
    internal static void RequestDelivery()
    {
        RunSta<object?>(() =>
        {
            dynamic? app = null;
            dynamic? session = null;
            try
            {
                app = CreateOutlookApplication();
                session = app.Session;
                session.SendAndReceive(false);
            }
            catch (COMException)
            {
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
            }
            finally
            {
                Release(session);
                Release(app);
            }

            return null;
        });
    }

    /// <summary>
    /// What Outlook's OWN signature engine reports while a draft of this run is open in its editor:
    /// Word's <c>EmailOptions.EmailSignature</c> - the new-message and reply/forward signatures it
    /// would use and the signatures it lists - read through the draft's WordEditor. The measuring
    /// instrument of the signature settings tests (G1-G3, research 2026-10-11): what Outlook itself
    /// makes of a relocated folder or a deployed default, beside what OutlookAI makes of it.
    /// <para>
    /// READ-ONLY. The draft must carry the test tag and this run's marker (S3); it is opened by
    /// EntryID - an inspector on a RE-OPENED item, the shape that has never crashed Outlook (runbook
    /// 4.6), never on an object a creator returned - and its inspector is closed DISCARDING, so nothing
    /// is saved. Any failure comes back in <see cref="OutlookSignatureEngineView.Error"/>, never thrown:
    /// it is a measurement, and "Outlook would not say" is one of its answers.
    /// </para>
    /// </summary>
    public static OutlookSignatureEngineView ReadSignatureEngine(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadSignatureEngine));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the signature-engine read.");
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to open the item: its subject does not carry both the test tag and this run's marker (S3).");
                }

                // PROMOTED ON PURPOSE, kept so on 2026-11-20 when the layout readers stopped promoting (runbook 4.15): this
                // reads what Outlook's own signature engine reports in a compose window, and it was measured through a
                // promoted one (G1-G3); a never-activated inspector was not measured to report the same. Promoting a draft
                // is the step the mso40uiwin32client.dll crash needs, so the promotions are the ones T1
                // DraftReadPromotionTests lists.
                inspector = item.GetInspector;
                document = ComposeSurface.PromoteForWordEditor(inspector!, out string? promoteError);
                if (document == null)
                {
                    return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), "no editor: " + (promoteError ?? "unknown"));
                }

                return ReadSignatureEngineOf(document);
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
            {
                return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Word's <c>EmailOptions.EmailSignature</c> as an open compose document reports it: the new-message and
    /// reply/forward signatures and every signature it lists. Never throws: a failure is in the view's Error.
    /// </summary>
    private static OutlookSignatureEngineView ReadSignatureEngineOf(object document)
    {
        dynamic? word = null;
        dynamic? signature = null;
        dynamic? entries = null;
        try
        {
            word = ((dynamic)document).Application;
            signature = word.EmailOptions.EmailSignature;
            string? newMessage = TryRead(() => (string?)signature.NewMessageSignature);
            string? reply = TryRead(() => (string?)signature.ReplyMessageSignature);
            List<string> names = new();
            entries = signature.EmailSignatureEntries;
            int count = (int)entries.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? entry = null;
                try
                {
                    entry = entries.Item(i);
                    names.Add((string)entry.Name);
                }
                finally
                {
                    Release(entry);
                }
            }

            return new OutlookSignatureEngineView(newMessage, reply, names, null);
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), ex.GetType().Name + ": " + ex.Message);
        }
        finally
        {
            Release(entries);
            Release(signature);
            Release(word);
        }
    }

    /// <summary>
    /// The compose ribbon's Signature button: where a person picks another signature, or the Signatures dialog, for
    /// the one message open (Office's control id, as Outlook's mail compose ribbon carries it).
    /// </summary>
    public const string SignatureMenuControl = "SignatureInsertMenu";

    /// <summary>
    /// How often the editor of a compose window is asked for, a second apart, before the reading gives up. The first
    /// compose window of an Outlook session answered NoWordEditor (0x80004005) while Word was still loading, on the
    /// first -SignatureSettings run (2026-11-18), where the second and third, moments later, answered at once.
    /// </summary>
    internal const int EditorAttempts = 10;

    /// <summary>
    /// What Outlook ITSELF puts in a new mail, a reply or a forward (Q200 (a), Q201): the compose item made the way
    /// Outlook's own New Email, Reply and Forward make one - an item added to the store's Drafts with the account
    /// <paramref name="accountSmtpAddress"/> sending, or <c>Reply()</c> / <c>Forward()</c> on a mail of this run - and an
    /// inspector opened ON THAT OBJECT, which is where Outlook inserts the default signature its settings name. Read
    /// from it: the <c>_MailAutoSig</c> region Outlook filled and the document's text, for the caller to tell which
    /// signature went in; whether the compose ribbon's Signature button (<see cref="SignatureMenuControl"/>) is
    /// enabled and visible; the account the item sends from and whom it is sent for; and Word's <c>EmailSignature</c> view.
    /// With no <paramref name="accountSmtpAddress"/> a new mail keeps the account Outlook gives it. With
    /// <paramref name="chooseByHand"/> the window is then shown and that test signature chosen from its Signature button's
    /// menu, as a person does (<see cref="OutlookSignatureMenu"/>), and the region and the text are read again.
    /// <para>
    /// NOTHING IS SAVED: the subject carries the test tag and this run's marker (S3), the item is never saved, and its
    /// inspector is closed DISCARDING. But an inspector opened on a creator's object, and closed, is the shape that
    /// crashed Outlook about once in forty on 2026-10-04 (<c>OLMAPI32.DLL+0x2E411</c>, runbook 4.6) - why the product
    /// never opens one, and why the live runner arms full crash dumps on every run. A failure comes back in
    /// <see cref="OutlookOwnSignatureReading.Error"/>, never thrown: it is a measurement. A refused source mail throws.
    /// </para>
    /// </summary>
    public static OutlookOwnSignatureReading ReadOutlookOwnSignature(
        string storeDisplayName, string? accountSmtpAddress, OutlookComposeKind kind, string? sourceEntryIdHex, string uniqueMarker,
        string? chooseByHand = null)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        if (kind != OutlookComposeKind.New && string.IsNullOrWhiteSpace(sourceEntryIdHex))
        {
            throw new ArgumentException("A reply or a forward needs the mail of this run it answers.", nameof(sourceEntryIdHex));
        }

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? accounts = null;
            object? account = null;
            dynamic? source = null;
            dynamic? item = null;
            dynamic? sendUsing = null;
            object? inspector = null;
            object? document = null;
            object? commandBars = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the signature reading.");
                string storeId = (string)store.StoreID;
                if (kind == OutlookComposeKind.New)
                {
                    drafts = store.GetDefaultFolder(16); // olFolderDrafts
                    items = drafts.Items;
                    item = items.Add(0); // olMailItem
                    if (accountSmtpAddress != null)
                    {
                        accounts = ns.Accounts;
                        account = FindAccountBySmtp(accounts, accountSmtpAddress)
                            ?? throw new InvalidOperationException("The account of the signature reading is not in the profile.");
                        OutlookComSession.SetSendUsingAccount((object)item, account);
                    }

                    item.Subject = TaggedSubject(uniqueMarker, "outlook-own-new");
                }
                else
                {
                    source = ns.GetItemFromID(sourceEntryIdHex, storeId);
                    string? sourceSubject = (string?)source.Subject;
                    if (!CarriesSubjectTag(sourceSubject)
                        || !sourceSubject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidOperationException(
                            "Refusing to answer the mail: its subject does not carry both the test tag and this run's marker (S3).");
                    }

                    item = kind == OutlookComposeKind.Reply ? source.Reply() : source.Forward();
                }

                string? sendingAccount = null;
                string? onBehalfOf = null;
                try
                {
                    sendUsing = item.SendUsingAccount;
                    sendingAccount = sendUsing != null ? (string?)sendUsing.SmtpAddress : null;
                    onBehalfOf = (string?)item.SentOnBehalfOfName;
                }
                catch (COMException)
                {
                }

                // HERE Outlook inserts the default signature its settings name: in the inspector of the object a
                // creator returned, and only there (runbook 4.6, item 6).
                // PROMOTED ON PURPOSE, kept so on 2026-11-20 when the layout readers stopped promoting (runbook 4.15):
                // what this measures is what Outlook's own signature engine puts into that compose window, and it was
                // measured with the window promoted; a never-activated inspector was not measured to show the same. T1
                // DraftReadPromotionTests lists the promotions that stay.
                inspector = item.GetInspector;
                string? promoteError = null;
                int editorAttempts = 0;
                while (document == null && editorAttempts < EditorAttempts)
                {
                    if (editorAttempts > 0)
                    {
                        PumpedStaRunner.PumpedWait(1000);
                    }

                    editorAttempts++;
                    document = ComposeSurface.PromoteForWordEditor(inspector!, out promoteError);
                }

                if (document == null)
                {
                    return OutlookOwnSignatureReading.Failed(
                        kind, sendingAccount, "no editor after " + editorAttempts + " attempt(s): " + (promoteError ?? "unknown"));
                }

                (bool regionFound, string? regionText, string? documentText) = ReadSignatureRegion(document);
                commandBars = ((dynamic)inspector!).CommandBars;
                (bool? enabled, string? enabledError) = TryMso(() => (bool)((dynamic)commandBars!).GetEnabledMso(SignatureMenuControl));
                (bool? visible, string? visibleError) = TryMso(() => (bool)((dynamic)commandBars!).GetVisibleMso(SignatureMenuControl));
                OutlookSignatureEngineView engine = ReadSignatureEngineOf(document);
                OutlookSignatureByHand? byHand = null;
                if (chooseByHand != null)
                {
                    ((dynamic)inspector!).Display(false);
                    string? notChosen = OutlookSignatureMenu.Choose(new IntPtr(ComposeSurface.TryGetWindowHandle(inspector)), chooseByHand);
                    PumpedStaRunner.PumpedWait(1500);
                    (bool Found, string? Region, string? Text) after = ReadSignatureRegion(document);
                    byHand = new OutlookSignatureByHand(chooseByHand, notChosen, after.Found, after.Region, after.Text);
                }

                return new OutlookOwnSignatureReading(
                    kind, sendingAccount, regionFound, regionText, documentText, enabled, visible, enabledError ?? visibleError,
                    engine, null, editorAttempts, onBehalfOf, byHand);
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
            {
                return OutlookOwnSignatureReading.Failed(kind, null, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                Release(commandBars);
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(sendUsing);
                Release(item);
                Release(source);
                Release(items);
                Release(drafts);
                Release(account);
                Release(accounts);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>What stands in a compose document's <c>_MailAutoSig</c> region, where Outlook puts a signature, and in the document. Read-only.</summary>
    private static (bool Found, string? RegionText, string? DocumentText) ReadSignatureRegion(object document)
    {
        object? bookmarks = null;
        object? region = null;
        object? regionRange = null;
        object? content = null;
        try
        {
            bookmarks = ((dynamic)document).Bookmarks;
            ((dynamic)bookmarks!).ShowHidden = true; // _MailAutoSig is a HIDDEN bookmark
            bool found = (bool)((dynamic)bookmarks).Exists("_MailAutoSig");
            string? regionText = null;
            if (found)
            {
                region = ((dynamic)bookmarks).Item("_MailAutoSig");
                regionRange = ((dynamic)region!).Range;
                regionText = (string?)((dynamic)regionRange!).Text;
            }

            content = ((dynamic)document).Content;
            return (found, regionText, (string?)((dynamic)content!).Text);
        }
        finally
        {
            Release(content);
            Release(regionRange);
            Release(region);
            Release(bookmarks);
        }
    }

    private static (bool? Value, string? Error) TryMso(Func<bool> read)
    {
        try
        {
            return (read(), null);
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or ArgumentException or InvalidCastException)
        {
            return (null, SignatureMenuControl + ": " + ex.GetType().Name + ": " + ex.Message);
        }
    }

    /// <summary>
    /// A mail of this run's message class, what it carries of a custom form (<see cref="FormProperties"/>) and its body format
    /// (READ-ONLY, tag and marker checked first, S3). A draft of the product's may carry no form: Outlook sends one that does
    /// as a <c>winmail.dat</c>.
    /// </summary>
    public static MailFormFacts ReadFormFacts(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadFormFacts));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the form read.");
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to read the item: its subject does not carry both the test tag and this run's marker (S3).");
                }

                return new MailFormFacts((string?)item.MessageClass ?? string.Empty, FormProperties.Read((object)item), (int)item.BodyFormat);
            }
            finally
            {
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// How Word lays out a draft of this run, paragraph by paragraph (<see cref="Q149Editor.ReadLook"/>): text,
    /// top border, style, font, spacing. The instrument of Q209 (a)'s check that a reply's or forward's own text sits
    /// above the quoted header block (<see cref="QuotedDraftLayout"/>).
    /// <para>
    /// READ-ONLY, the way <see cref="ReadSignatureEngine"/> is: the draft must carry the test tag and this run's
    /// marker (S3), it is opened by EntryID - an inspector on a re-opened item - its editor READ DIRECTLY, the inspector
    /// never activated, as the product's direct route reads one in a windowed Outlook, and its inspector closed
    /// DISCARDING, so nothing is saved. Throws when the editor cannot be had - an Outlook with no window refuses it: a
    /// layout check that read nothing must not pass.
    /// </para>
    /// <para>
    /// Not promoted since 2026-11-20 (the coordinator's direction, runbook 4.15): re-opening the product's drafts and promoting their inspectors is the step the mso40uiwin32client.dll crash needs, and
    /// this reader did it between the product's replies and forwards. <see cref="ReadDraftLookPromoted"/> keeps the
    /// promoted read for the one test of it. T1 <c>DraftReadPromotionTests</c> holds this reader to the direct read.
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLook(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly);
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/>, and the draft's own Normal style beside it (<see cref="Q149Editor.ReadNormalStyle"/>):
    /// what Q222 (a)'s check holds the agent's text to (<see cref="QuotedDraftLayout.AssertTextInTheNormalStyle"/>).
    /// READ-ONLY and read directly, as <see cref="ReadDraftLook"/> is; T1 <c>DraftReadPromotionTests</c> holds it to that.
    /// </summary>
    public static (IReadOnlyList<WordParagraphLook> Look, WordStyleFacts Normal) ReadDraftLayout(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        WordStyleFacts? normal = null;
        IReadOnlyList<WordParagraphLook> look = ReadDraftLookThrough(
            storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly, document => normal = Q149Editor.ReadNormalStyle(document));
        return (look, normal ?? throw new InvalidOperationException("The draft's Normal style was not read."));
    }

    /// <summary>
    /// The layout readers' editor: read DIRECTLY, the inspector never activated, as the product's direct route reads one
    /// in a windowed Outlook. Throws when it cannot be had - a layout check that read nothing must not pass.
    /// </summary>
    private static object DraftEditorReadDirectly(object inspector)
    {
        Q149EditorRead read = Q149Editor.ReadEditor(inspector, ComposeSurface.DirectReadBudgetMilliseconds, Q149Editor.DirectReadIntervalMs);
        return read.Document
            ?? throw new InvalidOperationException("The draft's Word editor could not be had, read directly with its inspector never activated: " + Q149Editor.DescribeRead(read));
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/> with the editor had through the product's promotion,
    /// <see cref="ComposeSurface.PromoteForWordEditor(object, out string?)"/> - activated, and hidden again
    /// (B0: 40 of 40 in a windowed Outlook, when the promotion still parked the window off screen first).
    /// <para>
    /// PROMOTED ON PURPOSE, for <c>LiveDraftTests</c>' one test of the promoted read: the product promotes the first
    /// draft of every Outlook that has no window, and this keeps that route exercised where the readers no longer take
    /// it. re-opening the product's drafts and promoting their inspectors is the step the mso40uiwin32client.dll crash needs (runbook 4.15), so a derived draft made after it in the same Outlook may meet
    /// that crash.
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLookPromoted(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
            ComposeSurface.PromoteForWordEditor(inspector, out string? promoteError)
                ?? throw new InvalidOperationException("The draft's Word editor could not be had through the promotion: " + (promoteError ?? "unknown")));
    }

    /// <summary>
    /// The two readers' one body: the S3 refusal, the item re-opened by EntryID, its inspector, the editor
    /// <paramref name="editor"/> has from it, the layout, and the inspector closed discarding.
    /// </summary>
    private static IReadOnlyList<WordParagraphLook> ReadDraftLookThrough(
        string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object> editor, Action<object>? alsoRead = null)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadDraftLookThrough));

        return RunSta<IReadOnlyList<WordParagraphLook>>(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the layout read.");
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to open the item: its subject does not carry both the test tag and this run's marker (S3).");
                }

                inspector = item.GetInspector;
                document = editor(inspector!);
                List<WordParagraphLook> look = Q149Editor.ReadLook(document);
                alsoRead?.Invoke(document);
                return look;
            }
            finally
            {
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(item);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// What a tagged draft's OPEN compose window holds now (Q168 (b), the task pane tests): the window's
    /// handle, the draft and signature regions as <see cref="ComposeDocument"/> reads them - the code the
    /// add-in and the server share - the paragraphs of the draft region, the pictures in the signature
    /// region and how many of them are still links to a file (D47), and the paragraphs and pictures of the
    /// whole mail, which tell a signature put in twice or a picture left behind. Null when no open window
    /// shows it. Read only: nothing is saved, closed or changed.
    /// </summary>
    public static OpenDraftReading? ReadOpenDraft(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadOpenDraft));
        return RunSta<OpenDraftReading?>(() => WithOpenDraft(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            IntPtr window = IntPtr.Zero;
            if (inspector is NativeWindows.IOleWindow ole && ole.GetWindow(out IntPtr handle) == 0)
            {
                window = handle;
            }

            int draftEnd = ComposeDocument.FindDraftEnd(document);
            int paragraphs = 0;
            object? range = null;
            object? paragraphList = null;
            try
            {
                range = ((dynamic)document).Range(0, draftEnd);
                paragraphList = ((dynamic)range!).Paragraphs;
                paragraphs = (int)((dynamic)paragraphList!).Count;
            }
            finally
            {
                Release(paragraphList);
                Release(range);
            }

            (int pictures, int linked) = CountSignaturePictures(document);
            object? allParagraphs = null;
            object? allPictures = null;
            try
            {
                allParagraphs = ((dynamic)document).Paragraphs;
                allPictures = ((dynamic)document).InlineShapes;
                return new OpenDraftReading(
                    window,
                    ComposeDocument.ReadDraftText(document),
                    ComposeDocument.ReadSignatureText(document),
                    paragraphs,
                    pictures,
                    linked,
                    (int)((dynamic)allParagraphs!).Count,
                    (int)((dynamic)allPictures!).Count);
            }
            finally
            {
                Release(allPictures);
                Release(allParagraphs);
            }
        }));
    }

    /// <summary>
    /// Closes a tagged draft's open compose window WITHOUT saving (olDiscard): what is stored stays as it
    /// was saved, and the window's unsaved changes go. False when no open window shows the draft.
    /// </summary>
    public static bool CloseOpenDraftDiscarding(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(CloseOpenDraftDiscarding));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            ((dynamic)inspector).Close(1); // olDiscard
            return true;
        }) ?? false);
    }

    /// <summary>
    /// Changes a tagged draft in its OPEN compose window and saves nothing, as a person who is working in it does:
    /// <paramref name="subjectAddition"/> behind its subject, the test mailbox itself as a Cc recipient, and
    /// <paramref name="text"/> before its first line. False, with nothing changed, when no open window shows the draft or
    /// its editor is not there yet.
    /// </summary>
    public static bool ChangeOpenDraftWithoutSaving(string storeDisplayName, string entryIdHex, string uniqueMarker, string subjectAddition, string text)
    {
        RequireStrongMarker(uniqueMarker);
        _ = LiveStoreWriteGuard.Writable(storeDisplayName, StoreWriteKind.Draft, nameof(ChangeOpenDraftWithoutSaving));
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ChangeOpenDraftWithoutSaving));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            if (document == null)
            {
                return null;
            }

            object? item = null;
            object? recipients = null;
            object? recipient = null;
            object? start = null;
            try
            {
                item = ((dynamic)inspector).CurrentItem;
                ((dynamic)item!).Subject = (string)((dynamic)item).Subject + subjectAddition;
                recipients = ((dynamic)item).Recipients;
                recipient = ((dynamic)recipients!).Add(storeDisplayName);
                ((dynamic)recipient!).Type = 2; // olCC
                _ = (bool)((dynamic)recipient).Resolve();
                start = ((dynamic)document).Range(0, 0);
                ((dynamic)start!).InsertBefore(text);
                return true;
            }
            finally
            {
                Release(start);
                Release(recipient);
                Release(recipients);
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the Word document of a tagged draft's OPEN compose window (the draft-object probe,
    /// question 262): the write guard, and the same tag and marker check as <see cref="ReadOpenDraft"/>. Nothing it changes is
    /// stored unless <paramref name="saveAndClose"/> closes the window with olSave, or Outlook saves the draft by itself. False
    /// when no open window shows the draft.
    /// </summary>
    internal static bool WorkInOpenDraft(
        string storeDisplayName, string entryIdHex, string uniqueMarker, Action<object> work, bool saveAndClose = false)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkInOpenDraft));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(WorkInOpenDraft));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            work(document);
            if (saveAndClose)
            {
                ((dynamic)inspector).Close(0); // olSave
            }

            return true;
        }) ?? false);
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the mail item of a tagged draft's OPEN compose window, for what a person does there
    /// outside the text: attach a file, take one off. The same checks as <see cref="WorkInOpenDraft"/>, and nothing is
    /// saved. False when no open window shows the draft.
    /// </summary>
    internal static bool WorkOnOpenDraftItem(string storeDisplayName, string entryIdHex, string uniqueMarker, Action<object, object> work)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkOnOpenDraftItem));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(WorkOnOpenDraftItem));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            object item = ((dynamic)inspector).CurrentItem;
            try
            {
                work(item, document);
                return true;
            }
            finally
            {
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Saves a tagged draft from its open compose window and leaves the window open, as Outlook does by itself every few
    /// minutes (question 264). False when no open window shows the draft.
    /// </summary>
    internal static bool SaveOpenDraft(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveOpenDraft));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SaveOpenDraft));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            object item = ((dynamic)inspector).CurrentItem;
            try
            {
                ((dynamic)item).Save();
                return true;
            }
            finally
            {
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Begins a reply to a tagged mail in the reading pane, as a person does who clicks Reply there: a main window that is on the
    /// screen shows the mail's folder with its reading pane, the mail is selected, and the ribbon's own Reply is run. Nothing is
    /// saved or sent; <see cref="LeaveReadingPane"/> takes the reply away again and gives the window back what it showed.
    /// </summary>
    internal static ReadingPaneReply ReplyInReadingPane(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(ReplyInReadingPane));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReplyInReadingPane));
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            dynamic? stores = null;
            dynamic? store = null;
            object? mail = null;
            object? folder = null;
            object? explorer = null;
            object? shown = null;
            object? shownIn = null;
            object? bars = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                store = FindStore(stores, storeDisplayName)
                    ?? throw new InvalidOperationException("Store not found for the mail to reply to.");
                mail = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                RequireTagged((string?)((dynamic)mail!).Subject, uniqueMarker);
                folder = ((dynamic)mail).Parent;
                explorer = MainWindow((object)app, _ => true)
                    ?? throw new InvalidOperationException("Outlook shows no main window, so nobody can reply in its reading pane.");
                dynamic window = explorer;
                shown = window.CurrentFolder;
                shownIn = ((dynamic)shown!).Store;
                ReadingPaneReply reply = new(
                    NativeWindows.WindowOf(explorer), (string)((dynamic)shown).EntryID, (string)((dynamic)shownIn!).StoreID, (bool)window.IsPaneVisible(ReadingPane));

                window.CurrentFolder = folder;
                window.ShowPane(ReadingPane, true);
                window.Activate();
                object listed = mail;
                WaitForOutlook("the mail in the main window's list", () => (bool)window.IsItemSelectableInView(listed));
                window.ClearSelection();
                window.AddToSelection(listed);
                Thread.Sleep(2000); // the pane loads the mail, and the ribbon's Reply is for what it shows
                bars = window.CommandBars;
                ((dynamic)bars!).ExecuteMso("Reply");
                WaitForOutlook("the reply in the reading pane", () =>
                {
                    object? begun = window.ActiveInlineResponse;
                    Release(begun);
                    return begun != null;
                });
                return reply;
            }
            finally
            {
                Release(bars);
                Release(shownIn);
                Release(shown);
                Release(explorer);
                Release(folder);
                Release(mail);
                Release(store);
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the reply that stands in a main window's reading pane - its mail and its Word document -
    /// after the same checks as <see cref="WorkInOpenDraft"/>. False when none stands there.
    /// </summary>
    internal static bool WorkInReadingPane(string storeDisplayName, string uniqueMarker, Action<object, object> work)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkInReadingPane));
        RequireStrongMarker(uniqueMarker);
        return RunSta(() =>
        {
            object app = CreateOutlookApplication();
            object? explorer = null;
            object? reply = null;
            object? document = null;
            try
            {
                explorer = MainWindow(app, HoldsAReply);
                if (explorer == null)
                {
                    return false;
                }

                reply = ((dynamic)explorer).ActiveInlineResponse;
                RequireTagged((string?)((dynamic)reply!).Subject, uniqueMarker);
                RequireInStore(reply!, storeDisplayName);
                document = ((dynamic)explorer).ActiveInlineResponseWordEditor;
                work(reply!, document!);
                return true;
            }
            finally
            {
                Release(document);
                Release(reply);
                Release(explorer);
                Release(app);
            }
        });
    }

    /// <summary>Saves the reply in the reading pane, as Outlook does by itself, and returns the EntryID the draft has since.</summary>
    internal static string SaveReadingPaneReply(string storeDisplayName, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveReadingPaneReply));
        string? saved = null;
        bool there = WorkInReadingPane(storeDisplayName, uniqueMarker, (reply, _) =>
        {
            ((dynamic)reply).Save();
            saved = (string)((dynamic)reply).EntryID;
        });
        if (!there || saved == null)
        {
            throw new InvalidOperationException("No reply stands in the reading pane to be saved.");
        }

        LiveArtifactLedger.Record(storeDisplayName, saved, uniqueMarker, nameof(SaveReadingPaneReply));
        return saved;
    }

    /// <summary>
    /// Runs <paramref name="work"/> on every compose window whose mail carries the test tag and this run's marker - the
    /// inspector, its mail and its window - for a draft that is not known by its EntryID, because nobody saved it or because it
    /// came out of the reading pane. Returns how many there were.
    /// </summary>
    internal static int WorkInTaggedWindows(string storeDisplayName, string uniqueMarker, Action<object, object, IntPtr> work)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkInTaggedWindows));
        RequireStrongMarker(uniqueMarker);
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            object? inspectors = null;
            int worked = 0;
            try
            {
                inspectors = app.Inspectors;
                for (int i = (int)((dynamic)inspectors!).Count; i >= 1; i--)
                {
                    object? inspector = null;
                    object? mail = null;
                    try
                    {
                        inspector = ((dynamic)inspectors).Item(i);
                        mail = ((dynamic)inspector!).CurrentItem;
                        object of = mail!;
                        string? subject = TryRead(() => (string?)((dynamic)of).Subject);
                        if (CarriesSubjectTag(subject) && subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                        {
                            RequireInStore(of, storeDisplayName);
                            work(inspector!, of, NativeWindows.WindowOf(inspector));
                            worked++;
                        }
                    }
                    finally
                    {
                        Release(mail);
                        Release(inspector);
                    }
                }

                return worked;
            }
            finally
            {
                Release(inspectors);
                Release(app);
            }
        });
    }

    /// <summary>
    /// Ends what <see cref="ReplyInReadingPane"/> began: a reply that still stands in the reading pane is taken out of it, every
    /// compose window with a mail of this run is closed without saving, and the main window shows again what it showed.
    /// </summary>
    internal static void LeaveReadingPane(string storeDisplayName, string uniqueMarker, ReadingPaneReply begun)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(LeaveReadingPane));
        if (WorkInReadingPane(storeDisplayName, uniqueMarker, (reply, _) => ((dynamic)reply).Display()))
        {
            Thread.Sleep(2000);
        }

        _ = WorkInTaggedWindows(storeDisplayName, uniqueMarker, (inspector, _, _) => ((dynamic)inspector).Close(1)); // olDiscard
        _ = RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? ns = null;
            object? explorer = null;
            object? folder = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                explorer = MainWindow((object)app, window => NativeWindows.WindowOf(window) == begun.Window);
                if (explorer != null)
                {
                    folder = ns.GetFolderFromID(begun.FolderId, begun.FolderStoreId);
                    ((dynamic)explorer).CurrentFolder = folder;
                    ((dynamic)explorer).ShowPane(ReadingPane, begun.HadReadingPane);
                }

                return true;
            }
            finally
            {
                Release(folder);
                Release(explorer);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>OlPane.olPreview, the reading pane.</summary>
    private const int ReadingPane = 3;

    private static bool HoldsAReply(object explorer)
    {
        object? reply = ((dynamic)explorer).ActiveInlineResponse;
        Release(reply);
        return reply != null;
    }

    /// <summary>The first main window on the screen that <paramref name="isIt"/>, for the caller to release; null when there is none.</summary>
    private static object? MainWindow(object app, Func<object, bool> isIt)
    {
        object? explorers = null;
        try
        {
            explorers = ((dynamic)app).Explorers;
            int count = (int)((dynamic)explorers!).Count;
            for (int i = 1; i <= count; i++)
            {
                object explorer = ((dynamic)explorers).Item(i);
                if (NativeWindows.IsWindowVisible(NativeWindows.WindowOf(explorer)) && isIt(explorer))
                {
                    return explorer;
                }

                Release(explorer);
            }

            return null;
        }
        finally
        {
            Release(explorers);
        }
    }

    private static void RequireTagged(string? subject, string uniqueMarker)
    {
        if (!CarriesSubjectTag(subject) || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException(
                "Refusing to work on this mail: its subject does not carry both the test tag and this run's marker (S3).");
        }
    }

    /// <summary>Refuses a mail that lies in another store. One that was never saved lies nowhere yet, and may say so.</summary>
    private static void RequireInStore(object mail, string storeDisplayName)
    {
        object? folder = null;
        object? store = null;
        string? name = null;
        try
        {
            folder = ((dynamic)mail).Parent;
            store = ((dynamic)folder!).Store;
            name = (string?)((dynamic)store!).DisplayName;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) && string.IsNullOrEmpty(TryRead(() => (string?)((dynamic)mail).EntryID)))
        {
            return;
        }
        finally
        {
            Release(store);
            Release(folder);
        }

        if (!string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Refusing to work on this mail: it does not lie in the test mailbox.");
        }
    }

    private static void WaitForOutlook(string what, Func<bool> there)
    {
        System.Diagnostics.Stopwatch waited = System.Diagnostics.Stopwatch.StartNew();
        Exception? last = null;
        while (waited.Elapsed < TimeSpan.FromSeconds(60))
        {
            try
            {
                last = null;
                if (there())
                {
                    return;
                }
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                last = ex; // a view that is still loading does not answer
            }

            Thread.Sleep(500);
        }

        throw new TimeoutException("waited 60 s for " + what, last);
    }

    private static void RequireStrongMarker(string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the open compose window that shows the draft with entry id
    /// <paramref name="entryIdHex"/> in <paramref name="storeDisplayName"/>, after checking the draft's subject
    /// carries both the test tag and this run's marker (S3); default when no open window shows it.
    /// </summary>
    private static T? WithOpenDraft<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object, T> work)
    {
        dynamic app = CreateOutlookApplication();
        dynamic? ns = null;
        dynamic? stores = null;
        dynamic? store = null;
        object? inspectors = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            stores = ns.Stores;
            store = FindStore(stores, storeDisplayName)
                ?? throw new InvalidOperationException("Store not found for the open draft.");
            string storeId = (string)store.StoreID;
            inspectors = app.Inspectors;
            int count = (int)((dynamic)inspectors!).Count;
            for (int i = 1; i <= count; i++)
            {
                object? inspector = null;
                object? item = null;
                object? parent = null;
                object? itemStore = null;
                object? document = null;
                try
                {
                    inspector = ((dynamic)inspectors!)[i];
                    item = ((dynamic)inspector!).CurrentItem;
                    string? id = TryRead(() => (string?)((dynamic)item!).EntryID);
                    if (!string.Equals(id, entryIdHex, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    parent = ((dynamic)item!).Parent;
                    itemStore = ((dynamic)parent!).Store;
                    if (!string.Equals((string)((dynamic)itemStore!).StoreID, storeId, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string? subject = (string?)((dynamic)item!).Subject;
                    if (!CarriesSubjectTag(subject)
                        || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidOperationException(
                            "Refusing to read the open draft: its subject does not carry both the test tag and this run's marker (S3).");
                    }

                    document = ((dynamic)inspector!).WordEditor;
                    return work(inspector!, document!);
                }
                finally
                {
                    Release(document);
                    Release(itemStore);
                    Release(parent);
                    Release(item);
                    Release(inspector);
                }
            }

            return default;
        }
        finally
        {
            Release(inspectors);
            Release(store);
            Release(stores);
            Release(ns);
            Release(app);
        }
    }

    private static (int Pictures, int Linked) CountSignaturePictures(object document)
    {
        object? bookmarks = null;
        object? bookmark = null;
        object? range = null;
        object? shapes = null;
        try
        {
            bookmarks = ((dynamic)document).Bookmarks;
            ((dynamic)bookmarks!).ShowHidden = true;
            if (!(bool)((dynamic)bookmarks!).Exists(ComposeDocument.SignatureBookmark))
            {
                return (0, 0);
            }

            bookmark = ((dynamic)bookmarks!).Item(ComposeDocument.SignatureBookmark);
            range = ((dynamic)bookmark!).Range;
            shapes = ((dynamic)range!).InlineShapes;
            int count = (int)((dynamic)shapes!).Count;
            int linked = 0;
            for (int i = 1; i <= count; i++)
            {
                object? shape = null;
                object? link = null;
                try
                {
                    shape = ((dynamic)shapes!)[i];
                    try
                    {
                        link = ((dynamic)shape!).LinkFormat;
                    }
                    catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                    {
                        link = null;
                    }

                    if (link != null)
                    {
                        linked++;
                    }
                }
                finally
                {
                    Release(link);
                    Release(shape);
                }
            }

            return (count, linked);
        }
        finally
        {
            Release(shapes);
            Release(range);
            Release(bookmark);
            Release(bookmarks);
        }
    }

    private static string? TryRead(Func<string?> read)
    {
        try
        {
            string? value = read();
            return string.IsNullOrEmpty(value) ? null : value;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            return "(unreadable: " + ex.GetType().Name + ")";
        }
    }

    internal static T RunSta<T>(Func<T> work, TimeSpan? budget = null)
    {
        TimeSpan join = budget ?? DefaultStaBudget;
        T result = default!;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                result = work();
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        })
        {
            IsBackground = true,
            Name = "OutlookAI.TestMailer.Sta",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (!thread.Join(join))
        {
            throw new TimeoutException(
                "Test mailer STA operation timed out after "
                + join.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s.");
        }

        if (failure != null)
        {
            throw new InvalidOperationException("Test mailer operation failed.", failure);
        }

        return result;
    }

    internal static void Release(object? comObject) => ComObjects.Release(comObject);
}

/// <summary>What Outlook's own signature engine reported (<see cref="LiveOutlookTestMailer.ReadSignatureEngine"/>).</summary>
public sealed record OutlookSignatureEngineView(
    string? NewMessageSignature,
    string? ReplyMessageSignature,
    IReadOnlyList<string> Entries,
    string? Error);

/// <summary>Which compose window <see cref="LiveOutlookTestMailer.ReadOutlookOwnSignature"/> opens.</summary>
public enum OutlookComposeKind
{
    /// <summary>A new mail: an item added to the store's Drafts.</summary>
    New,

    /// <summary>A reply: <c>Reply()</c> on a mail of this run.</summary>
    Reply,

    /// <summary>A forward: <c>Forward()</c> on a mail of this run.</summary>
    Forward,
}

/// <summary>
/// A signature chosen by hand from a compose window's Signature button (<see cref="OutlookSignatureMenu"/>): which, why it
/// was not chosen or null, and the signature region and the text read afterwards.
/// </summary>
public sealed record OutlookSignatureByHand(string Name, string? NotChosen, bool SignatureRegionFound, string? SignatureRegionText, string? DocumentText);

/// <summary>
/// What Outlook itself put in a compose window it was given to fill (<see cref="LiveOutlookTestMailer.ReadOutlookOwnSignature"/>):
/// its signature region and text, the account the item sends from, the Signature button's state - null where it could
/// not be read, with <see cref="SignatureMenuError"/> saying why - and Word's signature engine; whom the item is sent for
/// (<c>SentOnBehalfOfName</c>), and what choosing a signature by hand gave, when that was asked for.
/// </summary>
public sealed record OutlookOwnSignatureReading(
    OutlookComposeKind Kind,
    string? SendingAccount,
    bool SignatureRegionFound,
    string? SignatureRegionText,
    string? DocumentText,
    bool? SignatureMenuEnabled,
    bool? SignatureMenuVisible,
    string? SignatureMenuError,
    OutlookSignatureEngineView Engine,
    string? Error,
    int EditorAttempts = 0,
    string? OnBehalfOf = null,
    OutlookSignatureByHand? ByHand = null)
{
    /// <summary>A reading that could not be taken, and why.</summary>
    public static OutlookOwnSignatureReading Failed(OutlookComposeKind kind, string? sendingAccount, string error)
    {
        return new OutlookOwnSignatureReading(
            kind, sendingAccount, false, null, null, null, null, null,
            new OutlookSignatureEngineView(null, null, Array.Empty<string>(), "not read"), error);
    }
}

/// <summary>
/// What <see cref="LiveOutlookTestMailer.FileTaggedItemInNewTestFolder"/> did: whether Outlook made
/// the folder, the name it gave it, and the item's new EntryID - or Outlook's refusal, with the item
/// left where it was.
/// </summary>
public sealed record TestFolderFiling(
    bool FolderCreated, string? FolderName, string? FolderEntryId, string? NewItemEntryId, string? Error);

/// <summary>
/// One attachment for <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/>: a FILE
/// (<paramref name="Path"/>, whose name on disk becomes the attachment's file name), optionally shown under
/// <paramref name="DisplayName"/>; or an embedded ITEM (<paramref name="EmbeddedEntryId"/>, this run's own
/// tagged item in the same store), which Outlook names after its subject.
/// </summary>
public sealed record NamedAttachment(string? Path, string? DisplayName = null, string? EmbeddedEntryId = null)
{
    /// <summary>What was asked for, for the test's record.</summary>
    public string Describe()
    {
        if (EmbeddedEntryId != null)
        {
            return "embedded item";
        }

        string file = "file '" + System.IO.Path.GetFileName(Path) + "'";
        return DisplayName == null ? file : file + " shown as '" + DisplayName + "'";
    }
}

/// <summary>What one named attachment holds after the draft's save, read back from Outlook.</summary>
public sealed record NamedAttachmentReading(string Requested, string? StoredFileName, string? StoredDisplayName, string? Error);

/// <summary>The draft <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/> saved, and what each attachment holds.</summary>
public sealed record NamedAttachmentDraft(string EntryId, IReadOnlyList<NamedAttachmentReading> Attachments);

/// <summary>
/// What <see cref="LiveOutlookTestMailer.ReadStoreIdentity"/> read off a store (Q114): its
/// <c>StoreID</c>, file, Exchange type, root folder id and the binary identity properties as hex -
/// null where the store does not keep one, with Outlook's hresult in <see cref="PropertyErrors"/>.
/// </summary>
public sealed record StoreIdentity(
    string StoreId,
    string? FilePath,
    int? ExchangeStoreType,
    bool? IsCachedExchange,
    string RootFolderEntryId,
    IReadOnlyDictionary<string, string?> Properties,
    IReadOnlyDictionary<string, string> PropertyErrors);

/// <summary>
/// What <see cref="LiveOutlookTestMailer.ReadFolderIdentity"/> read off a folder (Q114): its ids, its
/// name and path as Outlook has them now, the binary identity properties as hex (null when absent),
/// and whether <c>GetFolderFromID</c> opened it without a store id and from lower-case hex.
/// </summary>
public sealed record FolderIdentity(
    string EntryId,
    string StoreId,
    string Name,
    string FolderPath,
    string? ParentEntryId,
    IReadOnlyDictionary<string, string?> Properties,
    IReadOnlyDictionary<string, string> PropertyErrors,
    bool? OpensWithoutStoreId,
    string? WithoutStoreIdError,
    bool? OpensFromLowercaseHex);

/// <summary>One folder of <see cref="LiveOutlookTestMailer.ListFolderIdentities"/>: read only, never created.</summary>
public sealed record FolderListing(
    string EntryId, string Name, string FolderPath, int Depth, int ItemCount, string? FirstItemEntryId);

/// <summary>
/// What a test-folder rename, move or soft delete did to the folder's id (Q114): the id it was
/// changed by, the id the same COM object reported afterwards, the id found or re-opened afterwards,
/// and the name - or the refusal.
/// </summary>
public sealed record TestFolderChange(
    string EntryIdBefore, string? EntryIdOnSameObject, string? EntryIdAfter, string? Name, string? Error);

/// <summary>What <see cref="LiveOutlookTestMailer.ReadFormFacts"/> reads of a mail.</summary>
/// <param name="MessageClass">Its message class.</param>
/// <param name="Form">What it carries of a custom form.</param>
/// <param name="BodyFormat">Outlook's <c>BodyFormat</c>: 1 plain text, 2 HTML, 3 rich text.</param>
public sealed record MailFormFacts(string MessageClass, FormPropertyReading Form, int BodyFormat);

/// <summary>What a tagged draft's open compose window holds: see <see cref="LiveOutlookTestMailer.ReadOpenDraft"/>.</summary>
public sealed record OpenDraftReading(
    IntPtr Window,
    string DraftText,
    string SignatureText,
    int DraftParagraphs,
    int SignaturePictures,
    int SignaturePicturesLinked,
    int MailParagraphs,
    int MailPictures);

/// <summary>
/// Outlook's main window with a reply in its reading pane, and what it showed before
/// (<see cref="LiveOutlookTestMailer.ReplyInReadingPane"/>).
/// </summary>
internal sealed record ReadingPaneReply(IntPtr Window, string FolderId, string FolderStoreId, bool HadReadingPane);
