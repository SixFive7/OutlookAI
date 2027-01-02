// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live tests' own hands in Outlook: it sends a tagged mail from the test mailbox to itself, and changes and
/// deletes only what carries both the tag and the run's marker. It is in the test project, so the server has nothing of
/// it. Each call runs on a short-lived STA thread of its own.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The tag without its brackets, in its one spelling: <see cref="SubjectTag"/> and
    /// <see cref="TestFolderNamePrefix"/> are made of it. Outlook's DASL <c>LIKE</c> filters look for this text and
    /// never for the brackets: in a pattern <c>[</c> begins a set of characters, and then nearly every subject matches,
    /// real mail included. <c>T1/CorpusTagSeparationTests</c> keeps the tag of the generated mailboxes apart from it.
    /// </summary>
    public const string TagText = "OutlookAI-McpTest";

    /// <summary>The tag that the subject of every test item must carry.</summary>
    public const string SubjectTag = "[" + TagText + "]";

    /// <summary>
    /// What the name of every test folder must contain. The cleanup compares it exactly, and only in this class.
    /// </summary>
    public const string TestFolderNamePrefix = TagText + "-Folder";

    /// <summary>
    /// Whether <paramref name="subject"/> carries <see cref="SubjectTag"/>, compared letter for letter. Every delete,
    /// move and refusal of this class and every sweep goes by this. It must never become a pattern or a comparison by
    /// language: that can match real mail. Without a subject there is no tag.
    /// </summary>
    public static bool CarriesSubjectTag([NotNullWhen(true)] string? subject)
    {
        return subject != null && subject.Contains(SubjectTag, StringComparison.Ordinal);
    }

    /// <summary>
    /// Whether <paramref name="subject"/> has <see cref="SubjectTag"/> in any letter case. Only for filters that read,
    /// and leave test items out of what a search or a count gives. A delete goes by <see cref="CarriesSubjectTag"/>.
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
    /// The default folders that are swept for test items: Drafts (16), Inbox (6), Sent Items (5), the Outbox (4), Junk
    /// Email (23), the four Sync Issues folders (19 to 22), in the test mailbox also Contacts and the Calendar
    /// (<see cref="FoldersToSweep"/>), and last Deleted Items (3), where Delete() puts what the others held.
    /// <para>
    /// A test mail can get into some of these by itself. Outlook files copies in the Sync Issues folders of a cached
    /// Exchange mailbox, an Outlook without a window can leave a mail in the Outbox, and Outlook or Exchange can file
    /// one in Junk Email.
    /// </para>
    /// <para>
    /// The Archive folder is left out: somebody's archive can hold 100,000 mails, and a count over them takes minutes.
    /// A cleanup of the test mailbox passes <see cref="HubSweepFolderIdsWithArchive"/>.
    /// </para>
    /// </summary>
    private static readonly int[] SweepFolderIds = { 16, 6, 5, 4, 23, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// The same folders with the Archive folder (39), where archive_mail puts test mails. For the small test mailbox
    /// only: see <see cref="SweepFolderIds"/>.
    /// </summary>
    public static readonly int[] HubSweepFolderIdsWithArchive = { 16, 6, 5, 39, 4, 23, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// Sync Issues (20), Conflicts (19), Local Failures (21) and Server Failures (22), for a sweep of these alone.
    /// </summary>
    public static readonly int[] SyncIssuesFolderIds = { 20, 19, 21, 22 };

    /// <summary>
    /// How many rows the count of every store asks of a folder's table in one call. With 200 a store's whole budget of
    /// 25,000 items takes about 125 calls. A larger block would hold more of somebody's subjects in this process at one
    /// time: each row brings its subject along, which becomes one yes or no and is dropped.
    /// </summary>
    public const int CensusTableRowBatch = 200;

    /// <summary>
    /// How long an ordinary operation may take before the wait gives up. Each of them is a handful of COM calls, so
    /// three minutes say that Outlook hangs.
    /// </summary>
    internal static readonly TimeSpan DefaultStaBudget = TimeSpan.FromMinutes(3);

    /// <summary>
    /// How long the count of every store may take. It has to outlive
    /// <see cref="CensusIdentityPlan.DefaultIdentityTimeBudgetMs"/>, after which the reading of single items stops and
    /// the rest is only counted. With the two equal this wait would end a count that was working, and every live test
    /// would be refused. T1 holds the order.
    /// </summary>
    internal static readonly TimeSpan CensusStaBudget =
        TimeSpan.FromMilliseconds(CensusIdentityPlan.DefaultIdentityTimeBudgetMs) + DefaultStaBudget;

    /// <summary>
    /// Sends a mail from <paramref name="smtpAddress"/> to itself, and refuses when that account is not in the profile:
    /// the tests may send from the test mailbox to the test mailbox and nowhere else. Returns when it was sent, in UTC.
    /// With <paramref name="plainText"/> it is a plain-text mail; without it Outlook makes it in the format it writes
    /// new mail in, HTML on every test machine. With <paramref name="heldFor"/> Outlook is told to deliver it no sooner
    /// than that from now, so it waits in the Outbox and the caller takes it out of there.
    /// </summary>
    public static DateTime SendSelfMail(
        string smtpAddress, string subject, string body, string? attachmentPath, bool plainText = false, TimeSpan? heldFor = null)
    {
        return SendSelfMailWithAttachments(
            smtpAddress, subject, body, attachmentPath == null ? null : new[] { attachmentPath }, plainText ? 1 : null, heldFor: heldFor);
    }

    /// <summary>
    /// The same with several attachments.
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

        // Where mail reaches the internet, the one address this sends to has to be the test mailbox's, and the subject
        // needs the run's marker beside the tag.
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
                                // Attachments.Add gives back the attachment it made. Released here, and not by the
                                // garbage collector after the mail was sent.
                                object? added = attachments.Add(attachmentPath);
                                Release(added);
                            }
                        }
                        finally
                        {
                            Release(attachments);
                        }
                    }

                    // Has to be set before Send. A plain assignment through dynamic does nothing and gives no error,
                    // and the mail then goes out from the default account. So the property is set by its own accessor,
                    // and the account is read back before the mail is sent: another one stops it.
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

                    // Send() only puts the mail in the Outbox. An Outlook that the tests started themselves, without a
                    // window, can leave it there, and the mail then never arrives. So ask for delivery. A profile can
                    // refuse that; the wait for the mail decides.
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

                // The clock on the wall and not a stopwatch: a caller compares this with the time that Outlook puts on
                // the mail when it arrives. How long a test waits is measured by LiveWaitBudget.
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
    /// On the Exchange VM's test account (<see cref="LiveRunItemCheck.Current"/>): refuses a subject without this run's
    /// marker beside the tag, because no sweep, of this run or a later one, could take such an item back. Anywhere else
    /// it does nothing.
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
    /// Deletes every item in the store's swept folders (<see cref="SweepFolderIds"/>, or <paramref name="folderIds"/>)
    /// whose subject contains both the tag and <paramref name="uniqueMarker"/>, so only what this run made. Delete()
    /// moves an item to Deleted Items, and that folder comes last, so there it is deleted for good. Returns how many
    /// were deleted.
    /// </summary>
    public static int DeleteTaggedArtifacts(string storeDisplayName, string uniqueMarker, int[]? folderIds = null)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(DeleteTaggedArtifacts));
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe delete filter (S3).", nameof(uniqueMarker));
        }

        bool withContacts = LiveStoreWriteGuard.Allowlist.HoldsTestContacts(storeDisplayName);
        if (withContacts)
        {
            LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Contact, nameof(DeleteTaggedArtifacts));
        }

        IReadOnlyList<int> folders = FoldersToSweep(folderIds, withContacts);
        return WithStore(storeDisplayName, "the clean-up", (ns, store) =>
        {
            int deleted = 0;
            foreach (int folderId in folders)
            {
                if (folderId != ContactsFolderId && folderId != CalendarFolderId)
                {
                    deleted += DeleteMatchingInFolder((object)ns, store, folderId, uniqueMarker);
                }

                if (withContacts && folderId is ContactsFolderId or CalendarFolderId or DeletedItemsFolderId)
                {
                    deleted += DeleteTaggedContacts((object)ns, (object)store, folderId, uniqueMarker);
                }
            }

            return deleted;
        });
    }

    /// <summary>
    /// The cleanup after a mail that was sent: its copies in the Inbox and in Sent Items can show up after a sweep
    /// found nothing. So it deletes and counts until the count has stayed zero for <paramref name="stableFor"/>, and
    /// throws when <paramref name="window"/> is over. Returns how many were deleted.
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
        // By a stopwatch, because this decides when a mailbox is clean: a clock that jumps forward would end it with
        // test mails still in a real mailbox.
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
    /// The last count after a test that sends. A copy can show up even after
    /// <see cref="DeleteTaggedArtifactsUntilStableZero"/> found nothing for its whole time. So what is found here is
    /// deleted once more, by tag and marker, and only what is left after that is returned: assert that it is 0.
    /// <paramref name="stragglersPurged"/> is for the test's output.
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
    /// Deletes one item by its EntryID, and refuses unless its subject, or for a contact another of its texts
    /// (<see cref="TagTexts"/>), carries both the tag and <paramref name="uniqueMarker"/>. It goes to the store's
    /// Deleted Items; <see cref="DeleteTaggedArtifacts"/> deletes it for good. Returns true when the item was there.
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

        // Written down before the delete: when Outlook crashes before it is done, the sweep at the end of the run still
        // finds the item by this EntryID.
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(DeleteItemByEntryId));
        return WithStore(storeDisplayName, "the delete by EntryID", (ns, store) =>
        {
            dynamic? item = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// The one write that a mailbox other than the test mailbox ever gets: deletes one leftover test mail, which the
    /// mailbox's owner confirmed by its EntryID, out of the Deleted Items of the Exchange VM's real mailbox, and
    /// nothing else. <see cref="LiveStoreWriteGuard"/> refuses that mailbox and must go on doing so, so this does not
    /// ask it. Its own gate is <see cref="ConfirmedLeftover.RefusalFor"/>: that machine's profile, the one declared
    /// bystander and never the test mailbox. It goes by the item's EntryID and its subject together, both exactly
    /// (<see cref="ConfirmedLeftover.IsTheItem"/>).
    /// <para>
    /// Only when the item reads back as gone is the removal recorded (<see cref="ConfirmedRemovals"/>), so that the
    /// count of every store does not take it for a lost mail. That count knows an item by the EntryID of the folder's
    /// table, so that one is recorded. In a cached Exchange mailbox it is a short one of 24 bytes that holds for this
    /// Outlook session; the confirmed one is the long one of 70 bytes that the item itself gives.
    /// </para>
    /// <para>
    /// A second run finds nothing and writes nothing. It gives counts only, and nothing of any other item.
    /// </para>
    /// </summary>
    public static DeletedItemsPurge RemoveConfirmedLeftover(LiveTestSettings settings, string store, ConfirmedLeftover leftover)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(leftover);
        string? refusal = leftover.RefusalFor(settings.MachineProfile, settings.BystanderStoreDisplayNames, settings.TestHubStoreDisplayName, store);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }

        return WithStore(store, "the removal of the confirmed leftover", (ns, storeObject) =>
        {
            object? deletedItems = null;
            try
            {
                string storeId = (string)storeObject.StoreID;
                if (ResolveWithoutCreating((object)ns, (object)storeObject, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out _)
                    != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException("The bystander's Deleted Items could not be opened; nothing was removed.");
                }

                (DeletedItemsPurge purge, string? tableEntryId) = PurgeFromDeletedItems((object)ns, storeId, deletedItems!, leftover);
                if (purge.Purged && purge.Gone && tableEntryId != null)
                {
                    // Under the EntryID by which the count of every store knows it: the table's, in this Outlook
                    // session.
                    ConfirmedRemovals.Record(new ConfirmedRemoval(store, tableEntryId));
                }

                return purge;
            }
            finally
            {
                Release(deletedItems);
            }
        });
    }

    /// <summary>
    /// Deletes the item that <paramref name="pin"/> names, by its long EntryID and its exact subject, out of
    /// <paramref name="deletedItems"/> for good, and nothing else. It has no gate of its own; both callers have one
    /// (<see cref="RemoveConfirmedLeftover"/>, <see cref="PurgeTaggedItemFromDeletedItems"/>).
    /// <para>
    /// Exactly one of the folder's tagged rows must be the item, or nothing is written. The item is opened anew from
    /// its row, checked again, and must be in this folder. It must not be the copy that a move gave back: Delete() on
    /// that one can return without an error and leave the item where it is. At the end rows and count are read again
    /// (<see cref="DeletedItemsPurge.ReadsGone"/>).
    /// </para>
    /// </summary>
    /// <returns>What it did, and the table's EntryID of the item, or null when it deleted nothing.</returns>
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
    /// The trial of that delete, first half: moves one item of this run to its store's Deleted Items, and reads back
    /// the copy's EntryID and the long EntryIDs of the rows there with its subject. With
    /// <paramref name="deleteReturnedCopy"/> it first calls Delete() on the copy that the move gave back, so that the
    /// trial shows whether that deletes it. Refuses unless the store may be moved and deleted in, and the item carries
    /// the tag and <paramref name="uniqueMarker"/>.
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
        return WithStore(storeDisplayName, "the move to Deleted Items", (ns, store) =>
        {
            object? deletedItems = null;
            dynamic? item = null;
            dynamic? moved = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// The trial of that delete, second half: <see cref="PurgeFromDeletedItems"/> on an item of this run in the store's
    /// Deleted Items, named by its long EntryID and its exact subject. Refuses unless the store may be deleted in and
    /// the pin's subject carries the tag and <paramref name="uniqueMarker"/>. It records no removal, because the count
    /// of every store does not go by the test mailbox.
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

        return WithStore(storeDisplayName, "the purge from Deleted Items", (ns, store) =>
        {
            object? deletedItems = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// The rows of a folder whose subject has the tag's text, as EntryID and subject. Read from a table, so no item is
    /// opened. Outlook's own filter only makes the list shorter: every caller compares each row itself, letter for
    /// letter. Throws when the table cannot be read, so that such a folder never looks empty.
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
    /// The same rows, each with the long EntryID that its item gives: in a cached Exchange mailbox the table gives a
    /// short one. Each item is opened only to read that, and released. A row whose item does not open has none, and
    /// then matches no pin.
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

    /// <summary>One such row: the table's EntryID, the item's long one, and the subject.</summary>
    private sealed record TaggedRow(string? TableEntryId, string? LongTermEntryId, string? Subject);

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

    /// <summary>Whether two EntryIDs are the same; the letter case of the hex does not count.</summary>
    private static bool SameEntryId(string? left, string? right)
    {
        return !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right)
            && string.Equals(left.Trim(), right.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Appends text to the body of one draft of this run and saves it, so that the draft no longer fits the confirm
    /// code it was given. Refuses unless the subject carries both the tag and <paramref name="uniqueMarker"/> and the
    /// item is still unsent.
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
    /// Replaces the <c>HTMLBody</c> of one draft of this run. It makes a draft whose signature picture is a link to a
    /// file (<c>file:///</c>) and not a picture in the mail (<c>cid:</c>), so that a test can show that an update puts
    /// the picture in. The same checks as <see cref="AppendToDraftBody"/>.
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
    /// Gives one received mail of this run what a mail to oneself lacks and a search looks in: a category, a flag with
    /// a title of its own, and in From another name than its sender's, as in a mail sent on somebody's behalf. The same
    /// check of tag and marker as <see cref="AppendToDraftBody"/>. Returns whether Outlook took the name; the rest has
    /// to succeed.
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

    /// <summary>
    /// Gives one received mail of this run another time of arrival, so that two can be whole hours apart. The same
    /// check of tag and marker as <see cref="AppendToDraftBody"/>. Throws when Outlook does not keep the time.
    /// </summary>
    public static void SetTimeReceived(string storeDisplayName, string entryIdHex, string uniqueMarker, DateTime receivedUtc)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SetTimeReceived));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe modify filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SetTimeReceived));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            const string DeliveryTime = "http://schemas.microsoft.com/mapi/proptag/0x0E060040"; // PR_MESSAGE_DELIVERY_TIME, in UTC
            dynamic? accessor = null;
            try
            {
                accessor = item.PropertyAccessor;
                accessor.SetProperty(DeliveryTime, DateTime.SpecifyKind(receivedUtc, DateTimeKind.Utc));
                item.Save();
                DateTime? kept = ComDateValue.FromTableValue((object?)accessor.GetProperty(DeliveryTime));
                if (!SameMail.AtOneTime(kept, receivedUtc))
                {
                    throw new InvalidOperationException("Outlook did not keep the time a mail was given as when it came in.");
                }

                return true;
            }
            finally
            {
                Release(accessor);
            }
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
    /// Opens one item by its EntryID and hands it to <paramref name="change"/>, but only when its subject carries both
    /// the tag and <paramref name="uniqueMarker"/>, so that only what this run made is ever changed. The caller asks
    /// the write guard, checks the marker and records the item before it comes here.
    /// </summary>
    private static T ChangeTaggedItem<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<dynamic, T> change)
    {
        return WithStore(storeDisplayName, "the change of an item", (ns, store) =>
        {
            dynamic? item = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// Every store entry of the profile with the mailbox it is, and every account with the store entry it delivers to
    /// (<see cref="LiveMailboxIdentity"/>). The mailbox is the store's <c>PR_STORE_RECORD_KEY</c>. Read-only, and no
    /// item, folder or address is read: an account gives its <c>DisplayName</c> and not its <c>SmtpAddress</c>, for
    /// which Outlook's Object Model Guard can ask the person.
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

                // A store that does not open fails the whole reading: nothing may be said about a mailbox that was not
                // seen.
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
        return WithStore(storeDisplayName, "its address", (ns, store) =>
        {
            return ((string)ns.CurrentProfileName, Convert.FromHexString((string)store.StoreID));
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
    /// Counts the items in the store's swept folders (<see cref="SweepFolderIds"/>, or <paramref name="folderIds"/>)
    /// whose subject contains <paramref name="subjectFragment"/>. This is the count that proves a run left nothing
    /// behind. Read-only, and it gives a number only. It reads a table with a DASL LIKE filter, or
    /// <c>Items.Restrict</c> where there is no table, and throws when a folder cannot be counted.
    /// </summary>
    public static int CountTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        RequireTagFragment(subjectFragment, "sweep");
        bool withContacts = LiveStoreWriteGuard.Allowlist.HoldsTestContacts(storeDisplayName);
        IReadOnlyList<int> folders = FoldersToSweep(folderIds, withContacts);
        return WithStore(storeDisplayName, "the artifact sweep", (ns, store) =>
        {
            int total = 0;
            foreach (int folderId in folders)
            {
                if (folderId != ContactsFolderId && folderId != CalendarFolderId)
                {
                    total += CountMatchingInFolder((object)ns, store, folderId, subjectFragment);
                }

                if (withContacts && folderId is ContactsFolderId or CalendarFolderId or DeletedItemsFolderId)
                {
                    total += CountTaggedContacts((object)ns, (object)store, folderId, subjectFragment);
                }
            }

            return total;
        });
    }

    /// <summary>
    /// One default folder's share of that count. The folder is looked up without making it
    /// (<see cref="ResolveWithoutCreating"/>). A folder the store does not have counts 0. One that could not be looked
    /// in throws: taken for empty, it would prove a clean mailbox that nobody saw. An Exchange store is asked once more
    /// for such a folder. Only "not found" says there that the mailbox has none; any other failure throws.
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
                // Counted with Items.Restrict below.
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

    /// <summary>PR_CREATION_TIME by its tag. A table gives a date that it is asked for by tag in UTC, not in the
    /// machine's zone.</summary>
    private const string CreationTimeUtcColumn = "http://schemas.microsoft.com/mapi/proptag/0x30070040";

    /// <summary>PR_LAST_MODIFICATION_TIME by its tag, in UTC the same way.</summary>
    private const string LastModificationTimeUtcColumn = "http://schemas.microsoft.com/mapi/proptag/0x30080040";

    /// <summary>
    /// For each swept folder of <paramref name="storeDisplayName"/>: how many items it holds, how many carry
    /// <paramref name="subjectFragment"/> when each subject is compared, how many the LIKE filter of
    /// <see cref="CountMatchingInFolder"/> finds, and when the tagged ones were made and last changed, in UTC. A filter
    /// that finds fewer than the comparison would be a cleanup that misses items. Read-only, one line for a folder with
    /// the larger of its two tagged counts. No subject is kept or written.
    /// </summary>
    public static IReadOnlyList<(string Text, int Tagged)> CensusTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        RequireTagFragment(subjectFragment, "census");
        IReadOnlyList<int> folders = FoldersToSweep(folderIds, LiveStoreWriteGuard.Allowlist.HoldsTestContacts(storeDisplayName));
        return WithStore<IReadOnlyList<(string Text, int Tagged)>>(storeDisplayName, "the census", (ns, store) =>
        {
            List<(string Text, int Tagged)> lines = new();
            foreach (int folderId in folders)
            {
                lines.Add(CensusOfFolder((object)ns, store, folderId, subjectFragment));
            }

            return lines;
        });
    }

    /// <summary>One folder's line of <see cref="CensusTaggedArtifacts"/>. The folder is looked up without making
    /// it.</summary>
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
                // Add returns a Column, a COM object of its own, released at once.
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
    /// The conversation ID and the whole text of the one mail in a store's Outbox with exactly
    /// <paramref name="subject"/>, or null when it is not there. Read-only, but it opens the mail, which can stop it from
    /// being sent: only for a mail that the test takes back.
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
    /// What is wrong with a list of the store's Outbox with each of <paramref name="columns"/> alone, and with all of
    /// them together, or null where Outlook gives the row of the one mail with exactly <paramref name="subject"/>.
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
    /// The EntryID of the one mail with exactly this subject, from a list of the folder with
    /// <paramref name="columns"/>, or null when it is not in the list; or the failure, when Outlook refuses the list or
    /// its rows.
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

    /// <summary>Hands the session, the store and its Outbox to <paramref name="read"/>. The Outbox is looked up without
    /// making it.</summary>
    private static T InTheOutboxOf<T>(string storeDisplayName, Func<dynamic, dynamic, object, T> read)
    {
        const int Outbox = 4; // olFolderOutbox
        return WithStore(storeDisplayName, "the read of its Outbox", (ns, store) =>
        {
            object? folder = null;
            try
            {
                if (ResolveWithoutCreating((object)ns, (object)store, Outbox, out folder, out _) != OutlookComSession.DefaultFolderResolution.Resolved)
                {
                    throw new InvalidOperationException(DescribeUnprovenFolder(Outbox));
                }

                return (T)read(ns, store, folder!);
            }
            finally
            {
                Release(folder);
            }
        });
    }

    /// <summary>
    /// The IDs and names of a mailbox's default folders, by Outlook's numbers. Read-only: a folder that the mailbox
    /// does not have is left out and not made.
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
    /// Refuses a fragment that is too short to mean something, and one with a quote or a <c>%</c>, which a DASL LIKE
    /// filter takes for its own.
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

    /// <summary>The default folders that a count of the whole store and the place of an item name by number.</summary>
    private static readonly int[] NamedDefaultFolderIds = { 16, 6, 5, 4, 20, 19, 21, 22, 10, 9, 3, 23 };

    /// <summary>
    /// How many items carry <paramref name="subjectFragment"/> in every folder of <paramref name="storeDisplayName"/>,
    /// swept or not: a tagged item in a folder that is not swept is one that the cleanup misses. There is a line for
    /// each folder that holds one, by its number or by its depth and item type, and a last line for the whole store.
    /// Read-only, counts only: no subject is kept or written.
    /// </summary>
    public static (IReadOnlyList<string> Lines, int Tagged, int TaggedOutsideTheSweep) CensusTaggedArtifactsInWholeStore(string storeDisplayName, string subjectFragment)
    {
        RequireTagFragment(subjectFragment, "census");
        return WithStore<(IReadOnlyList<string>, int, int)>(storeDisplayName, "the whole-store census", (ns, store) =>
        {
            dynamic? root = null;
            try
            {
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

    /// <summary>One folder of that count, and every folder below it to a depth of 32.</summary>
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
    /// The EntryIDs of <paramref name="store"/>'s default folders in <see cref="NamedDefaultFolderIds"/>, each with its
    /// number. Looked up without making any.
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

    /// <summary><see cref="WhereAreItems"/> for one item.</summary>
    public static string WhereIsItem(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return WhereAreItems(storeDisplayName, new[] { entryIdHex }, uniqueMarker)[0];
    }

    /// <summary>
    /// Where each item in <paramref name="entryIdsHex"/> is in <paramref name="storeDisplayName"/>, and whether its
    /// subject carries <paramref name="uniqueMarker"/>, for the cleanup after a crash of Outlook. An item is opened by
    /// its EntryID, so it is found also where no folder's table lists it, and the counts and the cleanup go by those
    /// tables. Read-only, and no subject is written.
    /// </summary>
    public static IReadOnlyList<string> WhereAreItems(string storeDisplayName, IReadOnlyList<string> entryIdsHex, string uniqueMarker)
    {
        ArgumentNullException.ThrowIfNull(entryIdsHex);
        return WithStore<IReadOnlyList<string>>(storeDisplayName, "the items' whereabouts", (ns, store) =>
        {
            string storeId = (string)store.StoreID;
            Dictionary<string, int> named = DefaultFolderNumbers((object)ns, store);
            List<string> where = new(entryIdsHex.Count);
            foreach (string entryIdHex in entryIdsHex)
            {
                where.Add(WhereIs((object)ns, storeId, named, entryIdHex, uniqueMarker));
            }

            return where;
        });
    }

    /// <summary><see cref="WhereAreItems"/> for one item, in an open session.</summary>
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
    /// The marker that a draft saved without one is recorded with in the ledger: this run's, when its subject carries
    /// it, because every fixture's marker ends in it (<see cref="LiveRunMarker.ForFixture"/>). Otherwise null, and the
    /// ledger does not take the draft.
    /// </summary>
    private static string? LedgerMarkerOf(string subject)
    {
        return subject.Contains(LiveRunMarker.Current, StringComparison.Ordinal) ? LiveRunMarker.Current : null;
    }

    /// <summary>How many ledger entries one call on an STA thread takes, so that thousands of drafts stay inside its
    /// time.</summary>
    internal const int LedgerChunk = 400;

    /// <summary>
    /// Looks each of <paramref name="entries"/> up by its EntryID, and where <paramref name="mayDelete"/> deletes each
    /// one that carries the tag and a marker it was recorded with (<see cref="LedgerPurgePlan"/>,
    /// <see cref="PurgeLedgerItem"/>). Then each is looked up once more, by its old and its new EntryID.
    /// <para>
    /// It reaches an item that no folder's table lists. After a crash of Outlook a store can hold one: it opens by its
    /// EntryID, and no table shows it (runbook 4.15).
    /// </para>
    /// <para>
    /// It gives counts only, no EntryID and no subject. A delete that fails is counted, and the item stays where it is.
    /// </para>
    /// </summary>
    public static LedgerSweepTally SweepLedgerEntries(string storeDisplayName, IReadOnlyList<LedgerEntry> entries, bool mayDelete, string stage)
    {
        ArgumentNullException.ThrowIfNull(entries);
        if (entries.Count == 0)
        {
            // Nothing is looked up and nothing written, so the guard is not asked: a store where only drafts and
            // deletes are allowed would refuse the move, and fail the run over nothing.
            return new LedgerSweepTally(storeDisplayName, mayDelete, stage);
        }

        // A move is asked of the guard only where the store allows one. The identity tests' store allows none of mail,
        // so a mail found outside its Deleted Items is left there and counted (LedgerAction.LeaveForWantOfAMove). A
        // contact is moved under the permission for contacts (LedgerPurgePlan.MayMove).
        bool mayMove = mayDelete && LiveStoreWriteGuard.Allowlist.IsAllowed(storeDisplayName, StoreWriteKind.Move);
        if (mayDelete)
        {
            if (mayMove)
            {
                LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(SweepLedgerEntries));
            }

            if (LiveStoreWriteGuard.Allowlist.IsAllowed(storeDisplayName, StoreWriteKind.Contact))
            {
                LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Contact, nameof(SweepLedgerEntries));
            }

            LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(SweepLedgerEntries));
        }

        LedgerSweepTally tally = new(storeDisplayName, mayDelete, stage);
        for (int start = 0; start < entries.Count; start += LedgerChunk)
        {
            List<LedgerEntry> chunk = entries.Skip(start).Take(LedgerChunk).ToList();
            _ = WithStore<object?>(storeDisplayName, "the ledger sweep", (ns, store) =>
            {
                SweepLedgerChunk((object)ns, (object)store, storeDisplayName, chunk, mayDelete, tally);
                return null;
            });
        }

        return tally;
    }

    /// <summary><see cref="SweepLedgerEntries"/> for one chunk, through one session.</summary>
    private static void SweepLedgerChunk(
        object ns, object store, string storeDisplayName, IReadOnlyList<LedgerEntry> chunk, bool mayDelete, LedgerSweepTally tally)
    {
        object? deletedItems = null;
        try
        {
            string storeId = (string)((dynamic)store).StoreID;
            string? deletedItemsId = null;
            if (ResolveWithoutCreating(ns, store, ConfirmedLeftover.DeletedItemsFolderId, out deletedItems, out bool exchangeStore)
                == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                deletedItemsId = TryRead<string>(() => (string?)((dynamic)deletedItems!).EntryID);
            }

            tally.ExchangeStore = exchangeStore;
            foreach (LedgerEntry entry in chunk)
            {
                tally.LookedUp++;
                (LedgerItemReading reading, string? subject, string? messageClass) = ReadLedgerItem(ns, storeId, entry.EntryId, deletedItemsId);
                if (reading == LedgerItemReading.NotFound)
                {
                    continue;
                }

                tally.Found++;
                LedgerAction action = LedgerPurgePlan.Decide(
                    reading, subject, entry.Markers, mayDelete, LedgerPurgePlan.MayMove(LiveStoreWriteGuard.Allowlist, storeDisplayName, messageClass));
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
                        // Deleted Items does not open without Outlook making it, so nothing is deleted.
                        tally.Errors++;
                    }
                    else
                    {
                        try
                        {
                            PurgeLedgerItem(ns, storeId, entry, action, deletedItems, ref movedEntryId);
                        }
                        catch (Exception ex) when (ex is InvalidOperationException || OutlookComSession.IsComCallFailure(ex))
                        {
                            tally.Errors++;
                        }
                    }
                }

                bool still = OpensByEntryId(ns, storeId, entry.EntryId)
                    || (!string.IsNullOrWhiteSpace(movedEntryId) && OpensByEntryId(ns, storeId, movedEntryId!));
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
        }
    }

    /// <summary>Where one ledger item is: not found by its EntryID, in Deleted Items, or elsewhere; its subject and its message class. Read-only.</summary>
    private static (LedgerItemReading Reading, string? Subject, string? MessageClass) ReadLedgerItem(object session, string storeId, string entryId, string? deletedItemsId)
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
                return (LedgerItemReading.NotFound, null, null);
            }

            string? subject = TagCarrier((object)item);
            string? messageClass = TryRead<string>(() => (string?)item.MessageClass);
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

            return (SameEntryId(parentId, deletedItemsId) ? LedgerItemReading.InDeletedItems : LedgerItemReading.Elsewhere, subject, messageClass);
        }
        finally
        {
            Release(parent);
            Release(item);
        }
    }

    /// <summary>
    /// Deletes one item of the ledger for good. It opens the item anew and checks it again, because it may have changed
    /// since it was judged. An item outside Deleted Items is moved there, opened by the EntryID that the move gave,
    /// checked again and deleted. It must not be the copy that the move returned: Delete() on that one can return
    /// without an error and leave the item there. <paramref name="movedEntryId"/> is set as soon as there is one, so
    /// that the look afterwards finds the moved copy also when a later step failed. Throws, with nothing deleted, when
    /// the item does not carry the tag and a recorded marker.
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
    /// Saves a tagged draft with the files at <paramref name="attachmentPaths"/> in the store's Drafts folder and
    /// returns its EntryID. A draft is indexed as a received mail is, and it does not depend on whether an Outlook
    /// without a window sends what is in its Outbox.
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

        return WithStore(storeDisplayName, "the attachment draft", (_, store) =>
        {
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            try
            {
                // From the store's own Drafts folder: a draft made with CreateItem goes to the Drafts of the default
                // mailbox.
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
            }
        });
    }

    /// <summary><c>OlAttachmentType.olByValue</c>.</summary>
    private const int OlByValue = 1;

    /// <summary><c>OlAttachmentType.olEmbeddeditem</c>.</summary>
    private const int OlEmbeddedItem = 5;

    /// <summary>
    /// The same, with the name of each attachment chosen by the caller, for <c>T2/LiveAttachmentNameEncodingTests</c>.
    /// Outlook leaves three ways open: the file's own name, which can hold <c>%</c> and none of <c>/ \ * ?</c>; a
    /// <c>DisplayName</c>, which can hold anything; and a mail as the attachment, which Outlook names after its
    /// subject. It refuses to write PR_ATTACH_LONG_FILENAME through the PropertyAccessor. Each attachment is read back
    /// after the save, and one that Outlook refuses is reported and not thrown.
    /// <para>
    /// <see cref="RefuseNamedAttachmentDraft"/> refuses before Outlook is asked anything. A mail as the attachment has
    /// to be one of this run in the same store, with both the tag and <paramref name="uniqueMarker"/> in its subject,
    /// or nothing is saved. The draft holds a copy; the mail itself stays where it was, for the caller's cleanup.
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

        return WithStore(storeDisplayName, "the named-attachment draft", (ns, store) =>
        {
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            dynamic? collection = null;
            List<string?> setErrors = new();
            try
            {
                string storeId = (string)store.StoreID;

                // From the store's own Drafts folder: a draft made with CreateItem goes to the Drafts of the default
                // mailbox.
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

                // What Outlook kept, in the order of the attachments.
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
            }
        });
    }

    /// <summary>
    /// Why <see cref="SaveTaggedDraftWithNamedAttachments"/> refuses a request, or null when it may run. It asks
    /// Outlook nothing, so T1 tries each case (<c>T1/AttachmentNameEncodingTests</c>).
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
    /// Makes one test folder with exactly the name given and moves one tagged item of this run into it, for
    /// <c>T2/LiveFolderNameEncodingTests</c>. The product cannot make a folder with a <c>/</c> in its name: it splits a
    /// folder's path there.
    /// <para>
    /// Refused before Outlook is asked anything (<see cref="RefuseTestFolderFiling"/>): a name that
    /// <see cref="DeleteTestFolders"/> would not remove, and a parent that is not a test folder, so that a real folder
    /// never gets a child. The item must carry both <see cref="SubjectTag"/> and <paramref name="uniqueMarker"/>.
    /// </para>
    /// <para>
    /// That Outlook refuses the name is an answer and not a failure: <see cref="TestFolderFiling.FolderCreated"/> is
    /// false, with Outlook's own message, and the item stays where it was. The folder's name is read back, because the
    /// index spells that one.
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

        return WithStore(storeDisplayName, "the test-folder filing", (ns, store) =>
        {
            dynamic? current = null;
            dynamic? folders = null;
            dynamic? created = null;
            dynamic? item = null;
            dynamic? moved = null;
            try
            {
                string storeId = (string)store.StoreID;

                // The item first, so that nothing is made when it is not this run's.
                item = ns.GetItemFromID(itemEntryId, storeId);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.Ordinal))
                {
                    throw new InvalidOperationException(
                        "Refusing to file: the item's subject does not carry both the test tag and this run's marker (S3).");
                }

                // The parent, looked up and never made.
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
            }
        });
    }

    /// <summary>
    /// Why <see cref="FileTaggedItemInNewTestFolder"/> refuses a request, or null when it may run. It asks Outlook
    /// nothing, so T1 tries each case (<c>T1/FolderNameEncodingTests</c>).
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

    // ------------------------------------------------------------------ the ids of folders

    /// <summary>
    /// Every property that MAPI documents as an ID of a folder, as the address that <c>PropertyAccessor</c> takes. One
    /// that a store does not keep is recorded as missing.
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

    /// <summary>The same for a store.</summary>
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
    /// What a store is called and what the IDs of its folders are made of: its <c>StoreID</c>, type, file, root
    /// folder's ID and <see cref="StoreIdentityProperties"/>. Read-only.
    /// </summary>
    public static StoreIdentity ReadStoreIdentity(string storeDisplayName)
    {
        return WithStore(storeDisplayName, "the identity read", (_, store) =>
        {
            dynamic? root = null;
            dynamic? accessor = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// A folder's IDs, opened by its own: <c>EntryID</c>, <c>StoreID</c>, name, <c>FolderPath</c>, its parent's ID,
    /// <see cref="FolderIdentityProperties"/>, and whether <c>GetFolderFromID</c> also opens it without the store's ID
    /// and from the ID in lower case. Throws when the ID does not open. Read-only.
    /// </summary>
    public static FolderIdentity ReadFolderIdentity(string storeDisplayName, string folderEntryId)
    {
        if (string.IsNullOrWhiteSpace(folderEntryId))
        {
            throw new ArgumentException("Folder EntryID required.", nameof(folderEntryId));
        }

        return WithStore(storeDisplayName, "the identity read", (ns, store) =>
        {
            dynamic? folder = null;
            dynamic? parent = null;
            dynamic? accessor = null;
            dynamic? withoutStore = null;
            dynamic? lowercase = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// Whether <paramref name="folderEntryId"/> still opens, and then the folder's name and <c>FolderPath</c>;
    /// otherwise Outlook's refusal. For an ID kept after its folder was deleted or made again. Read-only.
    /// </summary>
    public static (bool Opens, string? Name, string? FolderPath, string? Error) TryOpenFolder(string storeDisplayName, string folderEntryId)
    {
        return WithStore(storeDisplayName, "the open of a folder", (ns, store) =>
        {
            dynamic? folder = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// The ID of the child of <paramref name="parentEntryId"/> with exactly the name <paramref name="childName"/>, or
    /// null. Read-only.
    /// </summary>
    public static string? FindChildFolderEntryId(string storeDisplayName, string parentEntryId, string childName)
    {
        return WithStore(storeDisplayName, "the child lookup", (ns, store) =>
        {
            dynamic? parent = null;
            try
            {
                parent = ns.GetFolderFromID(parentEntryId, (string)store.StoreID);
                return FindChildEntryId((object)parent, childName);
            }
            finally
            {
                Release(parent);
            }
        });
    }

    /// <summary>The ID of the store's Deleted Items folder, where a deleted folder goes. Read-only.</summary>
    public static string ReadDeletedItemsEntryId(string storeDisplayName)
    {
        return WithStore(storeDisplayName, "the Deleted Items read", (_, store) =>
        {
            dynamic? deletedItems = null;
            try
            {
                deletedItems = store.GetDefaultFolder(3); // olFolderDeletedItems: every mail store has one
                return (string)deletedItems.EntryID;
            }
            finally
            {
                Release(deletedItems);
            }
        });
    }

    /// <summary>
    /// Whether an item's ID still opens, and the ID of the folder it is in. For an item whose folder was renamed or
    /// moved. Read-only.
    /// </summary>
    public static (bool Opens, string? ParentEntryId, string? Error) ReadItemParent(string storeDisplayName, string itemEntryId)
    {
        return WithStore(storeDisplayName, "the item read", (ns, store) =>
        {
            dynamic? item = null;
            dynamic? parent = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// Up to <paramref name="maxFolders"/> folders of a store, from its root down, each with its ID, name,
    /// <c>FolderPath</c>, depth, number of items and the ID of its first item, to compare with what the search index
    /// keeps about the same folder. Read-only.
    /// </summary>
    public static IReadOnlyList<FolderListing> ListFolderIdentities(string storeDisplayName, int maxFolders, int maxDepth)
    {
        return WithStore(storeDisplayName, "the folder listing", (_, store) =>
        {
            dynamic? root = null;
            try
            {
                root = store.GetRootFolder();
                List<FolderListing> listing = new();
                CollectFolderListing(root, listing, 1, maxFolders, maxDepth);
                return (IReadOnlyList<FolderListing>)listing;
            }
            finally
            {
                Release(root);
            }
        }, TimeSpan.FromMinutes(5));
    }

    /// <summary>
    /// Renames one test folder. Both the folder's name as Outlook has it and the new name must carry
    /// <see cref="TestFolderNamePrefix"/> (<see cref="RefuseTestFolderChange"/>), and the store must allow folder
    /// writes. Returns the folder's ID as read back afterwards and the name that Outlook kept.
    /// </summary>
    public static TestFolderChange RenameTestFolder(string storeDisplayName, string folderEntryId, string newName)
    {
        string? refusal = RefuseTestFolderChange(TestFolderNamePrefix, newName, null);
        if (refusal != null)
        {
            throw new ArgumentException(refusal, nameof(newName));
        }

        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(RenameTestFolder));
        return WithStore(storeDisplayName, "the test-folder rename", (ns, store) =>
        {
            dynamic? folder = null;
            dynamic? reopened = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// Moves one test folder into another test folder of the same store. Both must carry
    /// <see cref="TestFolderNamePrefix"/> as Outlook names them at that moment (<see cref="RefuseTestFolderChange"/>),
    /// so that no real folder gets or loses a child. Returns the ID that the same object gives after <c>MoveTo</c>, and
    /// the ID of the folder found by its name in the new parent: <c>MoveTo</c> returns nothing, so the second is the
    /// one that counts.
    /// </summary>
    public static TestFolderChange MoveTestFolder(string storeDisplayName, string folderEntryId, string newParentEntryId)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(MoveTestFolder));
        return WithStore(storeDisplayName, "the test-folder move", (ns, store) =>
        {
            dynamic? folder = null;
            dynamic? newParent = null;
            try
            {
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

                // The parent was read before the move and can still list its children as they were. So it is opened
                // anew by its ID and looked in again, for at most five seconds.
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
            }
        });
    }

    /// <summary>
    /// Deletes one test folder as the Delete key in Outlook does: <c>Folder.Delete</c> moves it to the store's Deleted
    /// Items. Returns the ID of the folder found there by its name. Refuses unless the folder carries
    /// <see cref="TestFolderNamePrefix"/> and holds only tagged items. <see cref="DeleteTestFolders"/> removes it from
    /// Deleted Items.
    /// </summary>
    public static TestFolderChange SoftDeleteTestFolder(string storeDisplayName, string folderEntryId)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(SoftDeleteTestFolder));
        return WithStore(storeDisplayName, "the test-folder delete", (ns, store) =>
        {
            dynamic? folder = null;
            dynamic? deletedItems = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// Why a test folder is not renamed, moved or deleted, or null when it may be. It asks Outlook nothing, so T1 tries
    /// each case (<c>T1/FolderIdentityLayoutTests</c>). A new name keeps the prefix, so that
    /// <see cref="DeleteTestFolders"/> still finds the folder.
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
    /// What is in every mail folder, every contacts folder and every calendar of <paramref name="storeDisplayName"/>,
    /// by the folder's path, for the count of every store before and after a run. Deleted Items, the Outbox and the
    /// Sync Issues folders are mail folders. Tasks, notes and the journal are left out: no test and no tool writes
    /// there. Read-only.
    /// <para>
    /// Contacts folders and calendars are listed whole (<see cref="CaptureContactsOrCalendar"/>). Every mail folder is
    /// counted, and one that <paramref name="plan"/> has room for is also read item by item. A count alone cannot tell
    /// a deleted mail from one that was filed, and misses a mail that went while another came. A subject becomes one
    /// yes or no, whether it carries <see cref="SubjectTag"/>, and is dropped, so nothing of another mailbox's mail is
    /// kept or logged.
    /// </para>
    /// <para>
    /// Throws when the store cannot be read: without this count no live test may run. A folder whose items do not read
    /// well is only counted, and so is one that the plan's time does not reach.
    /// </para>
    /// </summary>
    public static IReadOnlyDictionary<string, FolderCensus> CaptureMailFolderCensus(
        string storeDisplayName, CensusIdentityPlan plan)
    {
        ArgumentNullException.ThrowIfNull(plan);
        string purpose = "the count tripwire: '" + storeDisplayName + "'";
        return WithStore<IReadOnlyDictionary<string, FolderCensus>>(storeDisplayName, purpose, (ns, store) =>
        {
            dynamic? root = null;
            try
            {
                root = store.GetRootFolder();

                // Folders that get smaller by themselves: Deleted Items ages out, junk mail expires by a rule of the
                // server, and Outlook removes its own sync reports. Fewer items there are noted and do not fail the
                // run.
                //
                // Looked up without making them: GetDefaultFolder makes a missing one in a data file, and this count
                // must not change a mailbox. One that is not found this way is not marked, so a change there fails the
                // run.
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
            }
        }, CensusStaBudget);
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
    /// One folder's entry: its count, and its items when <paramref name="plan"/> has room for them. Items that did not
    /// read well are read once more, because mail that came in meanwhile or one failed call is over by then. When that
    /// fails too, the folder is only counted, and is still guarded.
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

                // The reason goes with the count, so that the verdict on this folder names the right limit.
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
    /// Reads a folder's items from its table, or returns null when the folder changed meanwhile or the table does not
    /// give what is needed. Null means that the folder is only counted, and never that nothing changed.
    /// <para>
    /// Not from the items themselves: that is five calls for each, and in an Exchange mailbox that is not cached every
    /// call goes to the server. And not with <c>Items.SetColumns</c>, which can leave an item's properties empty: one
    /// without an EntryID would look like one that is gone. A table's row without one is seen here.
    /// </para>
    /// <para>
    /// Three things have to agree: the table gives as many rows as the folder's count said, no EntryID comes twice, and
    /// the count is the same afterwards. Otherwise the reading is of two moments and is dropped.
    /// </para>
    /// </summary>
    private static List<CensusItem>? WalkFolderItems(dynamic folder, dynamic items, int expectedCount)
    {
        if (expectedCount < 0)
        {
            return null;
        }

        // An empty folder needs no table, and there are many. Its count is read again all the same: a mail can have
        // come in meanwhile.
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
                // Without the time, the size and the tag an item cannot be told from a filed one or from a test's, so
                // the folder is only counted.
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

                // The shape of the rows is checked in CensusTableRow, where a test without Outlook reaches it.
                if (!CensusTableRow.TryReadBlock(batch, wanted, columns.ColumnCount, out Array? rows)
                    || !CensusTableRow.ProjectRows(rows!, columns, walked, seen))
                {
                    return null;
                }
            }

            // More rows than the count said: the folder grew while it was read.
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
    /// Whether the folder still holds as many items as when the reading began. Otherwise the list is of two moments.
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
    /// Adds one column to a table, by the first of its spellings that the table takes. It says nothing when none is
    /// taken: <see cref="MapCensusColumns"/> reads the columns back, and that decides.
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

                // Add returns the Column it made. Released here, so that it does not wait for the garbage collector
                // until after the table is gone.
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
    /// Reads the names of the table's columns, once for a folder, because each name is a call to Outlook.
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
            // A map that cannot be used: the caller then only counts the folder.
            return new CensusColumnMap(-1, -1, -1, -1, 0, null);
        }
        finally
        {
            Release(columns);
        }
    }

    /// <summary>The store's test folders, counted by what they ask for (<see cref="TestFolderReading"/>).
    /// Read-only.</summary>
    public static TestFolderReading ReadTestFolders(string storeDisplayName)
    {
        return WithStore(storeDisplayName, "the test-folder check", (ns, store) =>
        {
            dynamic? root = null;
            dynamic? deleted = null;
            try
            {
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

                        // Each collection is held and released here, so that none waits for the garbage collector until
                        // after the folder is gone.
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
                        live++; // may hold something, so it counts as one that stands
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
            }
        });
    }

    /// <summary>
    /// Deletes every folder of the store whose name carries <see cref="TestFolderNamePrefix"/>, compared exactly, and
    /// refuses one that holds an item without the tag. It repeats until a fresh look finds none, and returns how many
    /// deletes were made.
    /// <para>
    /// In a cached Exchange mailbox an item must not be deleted while it is in the test folder. Outlook then marks that
    /// folder as "synchronizing local changes", and until Outlook is started again <c>Folders.Remove</c> cannot take it
    /// out of Deleted Items. A delete in a folder that stays, such as the Inbox, does no such harm. So the items are
    /// first moved to the Inbox and deleted there. Then the empty folder is deleted, and removed from Deleted Items
    /// with <c>Folders.Remove</c>.
    /// </para>
    /// </summary>
    public static int DeleteTestFolders(string storeDisplayName)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Folder, nameof(DeleteTestFolders));
        int total = 0;
        for (int pass = 0; pass < 6; pass++)
        {
            int actionsThisPass = WithStore(storeDisplayName, "the test-folder clean-up", (ns, store) =>
            {
                dynamic? root = null;
                try
                {
                    string storeId = (string)store.StoreID;
                    root = store.GetRootFolder();
                    List<(string EntryId, string Name, int Depth)> matches = new();
                    CollectTestFolders(root, matches, 0);

                    int actions = 0;
                    // The deepest first: a folder cannot be removed while a test folder in it still stands.
                    foreach ((string entryId, string name, int _) in matches.OrderByDescending(m => m.Depth))
                    {
                        if (!name.Contains(TestFolderNamePrefix, StringComparison.Ordinal))
                        {
                            continue; // looked at again before any delete
                        }

                        dynamic? folder = null;
                        dynamic? remaining = null;
                        try
                        {
                            folder = ns.GetFolderFromID(entryId, storeId);
                            EnsureFolderContainsOnlyTaggedItems(folder!);
                            EvictTaggedItemsViaInbox(store, folder!); // nothing is deleted inside the test folder
                            remaining = folder!.Items;
                            if ((int)remaining.Count == 0)
                            {
                                actions += RemoveEmptyTestFolder(store, folder!, entryId);
                            }
                        }
                        catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
                        {
                            // Gone already, or refused while the mailbox synchronizes. The next pass looks again.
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
                }
            });

            total += actionsThisPass;
            if (actionsThisPass == 0 && !ReadTestFolders(storeDisplayName).Any)
            {
                return total;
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
            // A folder that was made and deleted in one session of Outlook can stay in Deleted Items until Outlook is
            // started again. It is empty, so it holds no test item and no real mail. It is reported and does not fail
            // the run; the cleanup of a later run takes it.
            Console.WriteLine(
                $"[cleanup] {left.EmptyInDeletedItems} empty test folder(s) wedged in Deleted Items until Outlook restarts "
                + "(documented same-session limitation) - no items involved.");
            return total;
        }

        return total;
    }

    /// <summary>
    /// Moves every item of a test folder to the Inbox, a contact to Contacts and an appointment to the Calendar, and
    /// deletes it there (<see cref="DeleteTestFolders"/> says why). Each item's tag is checked once more before it is
    /// moved.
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
                        moved.Delete(); // goes to Deleted Items, which is swept last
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
    /// Removes one empty test folder: from Deleted Items for good, with <c>Folders.Remove</c>; from anywhere else to
    /// Deleted Items, where the next pass finds it. Returns how many deletes were made.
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
                // To Deleted Items. In a data file it keeps its EntryID there.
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
                            siblings.Remove(i); // for good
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
    /// Refuses a test folder that holds an item without the tag: a folder is deleted only with the tests' own items in
    /// it.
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
    /// One default folder's share of a cleanup. The folder is looked up without making it
    /// (<see cref="ResolveWithoutCreating"/>). One that the store does not have, or that could not be looked in, is
    /// skipped here; the count after every cleanup (<see cref="CountMatchingInFolder"/>) refuses to call the second one
    /// empty.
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

            folder = resolved!;

            // Asked first with a filter, which takes milliseconds: to open every item of a folder with thousands, as
            // Sync Issues can have, takes seconds. What is deleted is decided below, item by item, by tag and marker.
            if (!FolderMayContain(folder, uniqueMarker))
            {
                return 0;
            }

            items = folder.Items;
            int count = items.Count;
            // Backwards, because a delete moves the numbers of the items after it.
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
                    // Left where it is; the count after the cleanup finds it.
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
    /// Whether the folder may hold an item whose subject contains the marker. True when Outlook does not answer, so
    /// that a failure never skips the folder.
    /// </summary>
    private static bool FolderMayContain(dynamic folder, string uniqueMarker)
    {
        if (uniqueMarker.IndexOf('\'') >= 0 || uniqueMarker.IndexOf('%') >= 0)
        {
            return true; // a filter cannot hold these characters, so look at every item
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
    /// A store's default folder, looked up without making it, as the product does
    /// (<see cref="SpecialFolders.Resolve"/>); Contacts and the Calendar of a data file, which that does not find,
    /// through <see cref="CorpusDefaultFolders.Resolve"/>. <c>Store.GetDefaultFolder</c> makes a missing folder in a
    /// data file, such as Junk Email (23) or Archive (39), and a count or a cleanup must not add a folder to a mailbox.
    /// An Exchange store is asked directly; any other only when the folder is known to exist. The caller releases
    /// <paramref name="folder"/>.
    /// </summary>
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

    /// <summary>Names the folder by its number, and nothing of what the store holds.</summary>
    private static string DescribeUnprovenFolder(int olDefaultFolderId)
    {
        return "Default folder " + olDefaultFolderId.ToString(CultureInfo.InvariantCulture) + " of the swept store could "
            + "not be proven to exist without asking Outlook for it, which on this kind of store would CREATE it (Q84). "
            + "The zero-artifact sweep refuses to call a folder it could not look in empty - the store's PR_VALID_FOLDER_MASK "
            + "or its Inbox designations did not read here, which is what the Q84 guest verification exists to find.";
    }

    /// <summary>
    /// How many Explorers the running Outlook holds and the folder each shows, in one line for a test's output. It
    /// starts no Outlook: when none runs it says so. But it attaches through the class factory, so it must not be used
    /// while the Outlook it looks at may be closing. Read-only; a failure is a sentence and not an exception.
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
    /// <c>Explorers.Count</c> of the running Outlook, or null when none runs or it does not answer. Read-only, and not
    /// while that Outlook may be closing (<see cref="DescribeExplorers"/>).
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
    /// How many Explorers the running Outlook holds, whether each one's window is visible, and what
    /// <c>ActiveExplorer()</c> returns, for <c>T2/LivePinWindowTests</c>. Null when no Outlook runs or it does not
    /// answer. Read-only, and not while that Outlook may be closing (<see cref="DescribeExplorers"/>).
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

    /// <summary>Whether the Explorer's window is visible, or null when that could not be read.</summary>
    private static bool? WindowVisibility(object explorer)
    {
        IntPtr window = NativeWindows.WindowOf(explorer);
        return window == IntPtr.Zero ? null : NativeWindows.IsWindowVisible(window);
    }

    /// <summary>
    /// The account of the profile whose SMTP address is <paramref name="smtpAddress"/>, for the caller to release, or
    /// null.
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
    /// Asks Outlook to send what is in the Outbox and to fetch waiting mail, and ignores a refusal. A wait for a mail
    /// calls it again and again: <c>Send()</c> only puts a mail in the Outbox, and <c>SendAndReceive</c> returns before
    /// it is done and says nothing, so one call can fetch before the mail was handed over. Without a further call the
    /// mail waits for Outlook's own schedule, half an hour by default.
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
    /// The signatures that Outlook itself would use and lists, read from Word's <c>EmailOptions.EmailSignature</c>
    /// while a draft of this run is open in its editor. The signature settings tests compare it with what OutlookAI
    /// reads.
    /// <para>
    /// Read-only. The draft must carry the tag and this run's marker. It is opened by its EntryID, because an inspector
    /// on an object that Outlook has just made can crash Outlook (runbook 4.6), and closed without saving. A failure is
    /// in <see cref="OutlookSignatureEngineView.Error"/> and is not thrown.
    /// </para>
    /// </summary>
    public static OutlookSignatureEngineView ReadSignatureEngine(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadSignatureEngine));

        return WithStore(storeDisplayName, "the signature-engine read", (ns, store) =>
        {
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                if (!CarriesSubjectTag(subject)
                    || !subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        "Refusing to open the item: its subject does not carry both the test tag and this run's marker (S3).");
                }

                // PROMOTED ON PURPOSE: what Outlook's signature engine reports is known only for a compose window that
                // was activated. Reading a product's draft this way is a step that the crash in mso40uiwin32client.dll
                // needs (runbook 4.15), so T1 DraftReadPromotionTests lists each place that does it.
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
            }
        });
    }

    /// <summary>
    /// The signatures for a new mail and for a reply, and every signature, as Word's <c>EmailOptions.EmailSignature</c>
    /// gives them in an open compose document. Never throws: a failure is in the view's Error.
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
    /// Office's control id of the Signature button in the compose ribbon, where a person picks another signature for
    /// the open mail or opens the Signatures dialog.
    /// </summary>
    public const string SignatureMenuControl = "SignatureInsertMenu";

    /// <summary>
    /// How often the editor of a compose window is asked for, a second apart. The first compose window of an Outlook
    /// session answers NoWordEditor (0x80004005) while Word still loads; later ones answer at once.
    /// </summary>
    internal const int EditorAttempts = 10;

    /// <summary>
    /// What Outlook itself puts in a new mail, a reply or a forward. The item is made as Outlook's own commands make
    /// it: added to the store's Drafts with the account <paramref name="accountSmtpAddress"/> as sender, or
    /// <c>Reply()</c> or <c>Forward()</c> on a mail of this run. Its inspector is opened on that object, which is where
    /// Outlook puts in the default signature of its settings. Read are the <c>_MailAutoSig</c> region and the text,
    /// whether the Signature button (<see cref="SignatureMenuControl"/>) is enabled and visible, who sends the item and
    /// for whom, and Word's view of the signatures. Without <paramref name="accountSmtpAddress"/> a new mail keeps the
    /// account that Outlook gives it.
    /// <para>
    /// Nothing is saved: the item is never saved and its inspector is closed without saving. But an inspector that is
    /// opened on an object Outlook has just made, and closed again, crashes Outlook about once in forty times
    /// (<c>OLMAPI32.DLL+0x2E411</c>, runbook 4.6). The product never does it, and the live runner has crash dumps
    /// switched on for every run.
    /// </para>
    /// <para>
    /// A failure is in <see cref="OutlookOwnSignatureReading.Error"/> and is not thrown. A source mail without the tag
    /// and this run's marker throws.
    /// </para>
    /// </summary>
    public static OutlookOwnSignatureReading ReadOutlookOwnSignature(
        string storeDisplayName, string? accountSmtpAddress, OutlookComposeKind kind, string? sourceEntryIdHex, string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        if (kind != OutlookComposeKind.New && string.IsNullOrWhiteSpace(sourceEntryIdHex))
        {
            throw new ArgumentException("A reply or a forward needs the mail of this run it answers.", nameof(sourceEntryIdHex));
        }

        return WithStore(storeDisplayName, "the signature reading", (ns, store) =>
        {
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

                // Outlook puts in the default signature here: in the inspector of an object that it has just made, and
                // only there (runbook 4.6).
                // PROMOTED ON PURPOSE: what Outlook puts in is known only for a compose window that was activated. T1
                // DraftReadPromotionTests lists each place that activates one.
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
                return new OutlookOwnSignatureReading(
                    kind, sendingAccount, regionFound, regionText, documentText, enabled, visible, enabledError ?? visibleError,
                    engine, null, editorAttempts, onBehalfOf);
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
            ((dynamic)bookmarks!).ShowHidden = true; // _MailAutoSig is a hidden bookmark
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
    /// The message class, the parts of a custom form (<see cref="FormProperties"/>) and the body format of a mail of
    /// this run. A draft of the product may carry no form: Outlook sends such a mail with a <c>winmail.dat</c>.
    /// Read-only, with tag and marker checked first.
    /// </summary>
    public static MailFormFacts ReadFormFacts(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadFormFacts));

        return WithStore(storeDisplayName, "the form read", (ns, store) =>
        {
            dynamic? item = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// How Word lays out a draft of this run, paragraph by paragraph (<see cref="Q149Editor.ReadLook"/>). With it
    /// <see cref="QuotedDraftLayout"/> checks that the own text of a reply or a forward is above the quoted header.
    /// <para>
    /// Read-only. The draft must carry the tag and this run's marker. It is opened by its EntryID and closed without
    /// saving. Throws when there is no editor, as in an Outlook without a window: a check that read nothing must not
    /// pass.
    /// </para>
    /// <para>
    /// It must not promote the inspector. To open the product's drafts again and promote their inspectors is the step
    /// that the crash in mso40uiwin32client.dll needs (runbook 4.15), and this runs between the product's replies and
    /// forwards. The editor is read as the product reads it in an Outlook with a window. T1
    /// <c>DraftReadPromotionTests</c> holds it to that; <see cref="ReadDraftLookPromoted"/> is for the one test of the
    /// promoted read.
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLook(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly);
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/>, and the draft's own Normal style beside it
    /// (<see cref="Q149Editor.ReadNormalStyle"/>), which the agent's text has to be in
    /// (<see cref="QuotedDraftLayout.AssertTextInTheNormalStyle"/>). It reads the draft in the same way and must not
    /// promote it either.
    /// </summary>
    public static (IReadOnlyList<WordParagraphLook> Look, WordStyleFacts Normal) ReadDraftLayout(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        WordStyleFacts? normal = null;
        IReadOnlyList<WordParagraphLook> look = ReadDraftLookThrough(
            storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly, document => normal = Q149Editor.ReadNormalStyle(document));
        return (look, normal ?? throw new InvalidOperationException("The draft's Normal style was not read."));
    }

    /// <summary>
    /// The editor of an inspector that is not activated. Throws when there is none: a check that read nothing must not
    /// pass.
    /// </summary>
    private static object DraftEditorReadDirectly(object inspector)
    {
        Q149EditorRead read = Q149Editor.ReadEditor(inspector, ComposeSurface.DirectReadBudgetMilliseconds, Q149Editor.DirectReadIntervalMs);
        return read.Document
            ?? throw new InvalidOperationException("The draft's Word editor could not be had, read directly with its inspector never activated: " + Q149Editor.DescribeRead(read));
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/> with an editor that the product's promotion gives
    /// (<see cref="ComposeSurface.PromoteForWordEditor(object, out string?)"/>): the inspector is activated and hidden
    /// again.
    /// <para>
    /// PROMOTED ON PURPOSE, for the one test of it in <c>LiveDraftTests</c>: the product promotes the first draft of
    /// every Outlook that has no window. A reply or a forward made after it in the same Outlook can meet the crash in
    /// mso40uiwin32client.dll (runbook 4.15).
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLookPromoted(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
            ComposeSurface.PromoteForWordEditor(inspector, out string? promoteError)
                ?? throw new InvalidOperationException("The draft's Word editor could not be had through the promotion: " + (promoteError ?? "unknown")));
    }

    /// <summary>
    /// What the readers of a draft's layout share: the check of tag and marker, the item opened by its EntryID, the
    /// editor that <paramref name="editor"/> gives, the layout, and the inspector closed without saving.
    /// </summary>
    private static IReadOnlyList<WordParagraphLook> ReadDraftLookThrough(
        string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object> editor, Action<object>? alsoRead = null)
    {
        if (string.IsNullOrWhiteSpace(uniqueMarker) || uniqueMarker.Length < 12)
        {
            throw new ArgumentException("Marker too weak for a safe item filter (S3).", nameof(uniqueMarker));
        }

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadDraftLookThrough));

        return WithStore<IReadOnlyList<WordParagraphLook>>(storeDisplayName, "the layout read", (ns, store) =>
        {
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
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
            }
        });
    }

    /// <summary>
    /// What a tagged draft's open compose window holds now: the window's handle, the draft and the signature as
    /// <see cref="ComposeDocument"/> reads them for the add-in and the server, the number of paragraphs in the draft,
    /// the pictures in the signature and how many of them are links to a file, and the paragraphs and pictures of the
    /// whole mail, which show a signature that was put in twice or a picture that was left behind. Null when no open
    /// window shows the draft. Read-only.
    /// </summary>
    public static OpenDraftReading? ReadOpenDraft(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadOpenDraft));
        return RunSta<OpenDraftReading?>(() => WithOpenDraft(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            IntPtr window = NativeWindows.WindowOf(inspector);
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
    /// Closes a tagged draft's open compose window without saving: what was saved stays, and the window's other changes
    /// go. False when no open window shows the draft.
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
    /// Changes a tagged draft in its open compose window and saves nothing, as a person does who is working in it:
    /// <paramref name="subjectAddition"/> behind the subject, the test mailbox itself as a Cc recipient, and
    /// <paramref name="text"/> before the first line. False, with nothing changed, when no open window shows the draft
    /// or its editor is not there yet.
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
    /// Runs <paramref name="work"/> on the Word document of a tagged draft's open compose window, after the write guard
    /// and the check of tag and marker. What it changes is stored only when <paramref name="saveAndClose"/> closes the
    /// window with olSave, or when Outlook saves the draft by itself. False when no open window shows the draft.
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
    /// Runs <paramref name="work"/> on the mail item of a tagged draft's open compose window, for what a person does
    /// there outside the text: attach a file, or take one off. The same checks as <see cref="WorkInOpenDraft"/>, and
    /// nothing is saved. False when no open window shows the draft.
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
    /// Saves a tagged draft from its open compose window and leaves the window open, as Outlook does by itself every
    /// few minutes. False when no open window shows the draft.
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

    /// <summary>What a test says that needs a reply in the reading pane, where Outlook opens it in a window. What was
    /// tried follows.</summary>
    internal const string NoReplyInReadingPane =
        "NOT RUN: this Outlook opens a reply in a window of its own and not in the reading pane, so a person has to try this "
        + "(Docs/release-manual-checks.md, check 3). ";

    /// <summary>
    /// Begins a reply to a tagged mail in the reading pane, as a person does who clicks Reply there: a main window on
    /// the screen shows the mail's folder with its reading pane, the mail is selected, and Outlook's own Reply is run
    /// (<see cref="BeginInReadingPane"/>). Nothing is saved or sent; <see cref="LeaveReadingPane"/> takes the reply
    /// away again and gives the window back what it showed. Null where Outlook opens the reply in a window of its own,
    /// with what was tried in <paramref name="tried"/>: every test machine does that, whatever its screen, add-ins and
    /// settings (runbook 4.22).
    /// </summary>
    internal static ReadingPaneReply? ReplyInReadingPane(string storeDisplayName, string entryIdHex, string uniqueMarker, out string tried)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(ReplyInReadingPane));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReplyInReadingPane));
        ReadingPaneReply reply;
        try
        {
            (reply, tried) = BeginReplyInReadingPane(storeDisplayName, entryIdHex, uniqueMarker);
        }
        catch (InvalidOperationException)
        {
            _ = CloseTheRepliesInWindows();
            throw;
        }

        if (reply.Begun.Length > 0)
        {
            return reply;
        }

        int windows = CloseTheRepliesInWindows();
        LeaveReadingPane(storeDisplayName, uniqueMarker, reply);
        return windows > 0 ? null : throw new TimeoutException("No reply came up, in the reading pane or in a window. " + tried);

        int CloseTheRepliesInWindows() =>
            WorkInTaggedWindows(storeDisplayName, uniqueMarker, (inspector, _, _) => ((dynamic)inspector).Close(1)); // olDiscard
    }

    private static (ReadingPaneReply Reply, string Tried) BeginReplyInReadingPane(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return RunSta(() => WithOpenStore(storeDisplayName, "the mail to reply to", (app, ns, store) =>
        {
            object? mail = null;
            object? folder = null;
            object? explorer = null;
            object? shown = null;
            object? shownIn = null;
            try
            {
                mail = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                RequireTagged((string?)((dynamic)mail!).Subject, uniqueMarker);
                folder = ((dynamic)mail).Parent;
                explorer = MainWindow((object)app, _ => true)
                    ?? throw new InvalidOperationException("Outlook shows no main window, so nobody can reply in its reading pane.");
                dynamic window = explorer;
                shown = window.CurrentFolder;
                shownIn = ((dynamic)shown!).Store;
                ReadingPaneReply reply = new(
                    NativeWindows.WindowOf(explorer), (string)((dynamic)shown).EntryID, (string)((dynamic)shownIn!).StoreID,
                    (bool)window.IsPaneVisible(ReadingPane), Begun: string.Empty);

                if (NativeWindows.IsIconic(reply.Window))
                {
                    _ = NativeWindows.ShowWindow(reply.Window, NativeWindows.SW_RESTORE);
                }

                window.CurrentFolder = folder;
                window.ShowPane(ReadingPane, true);
                window.Activate();
                object listed = mail;
                WaitForOutlook("the mail in the main window's list", () => (bool)window.IsItemSelectableInView(listed));
                window.ClearSelection();
                window.AddToSelection(listed);
                Thread.Sleep(2000); // the pane loads the mail, and Reply is for what it shows
                string begun = BeginInReadingPane((object)app, explorer, reply.Window, out string tried);
                return (reply with { Begun = begun }, tried);
            }
            finally
            {
                Release(shownIn);
                Release(shown);
                Release(explorer);
                Release(folder);
                Release(mail);
            }
        }));
    }

    /// <summary>
    /// Runs Reply for the selected mail and says which of a person's ways brought the reply up in the reading pane: the
    /// ribbon's button, or Ctrl+R in the window that has the keyboard. Empty when neither did, with what each left
    /// behind in <paramref name="said"/>.
    /// </summary>
    private static string BeginInReadingPane(object app, object explorer, IntPtr window, out string said)
    {
        const ushort ControlKey = 0x11;
        const ushort RKey = 0x52;
        List<string> tried = new();
        foreach ((string way, Func<bool> reply) in new (string, Func<bool>)[]
        {
            ("the ribbon's Reply", () => OfTheRibbon(explorer, bars =>
            {
                bars.ExecuteMso("Reply");
                return true;
            })),
            ("Ctrl+R", () => Q149ForegroundHolder.BringForward(window) && TestInput.Press(ControlKey, RKey)),
        })
        {
            bool ran = reply();
            System.Diagnostics.Stopwatch waited = System.Diagnostics.Stopwatch.StartNew();
            while (ran && waited.Elapsed < TimeSpan.FromSeconds(20))
            {
                if (Said(() => HoldsAReply(explorer)) == bool.TrueString)
                {
                    said = string.Join(". ", tried);
                    return way;
                }

                Thread.Sleep(250);
            }

            tried.Add(way + (ran ? " ran" : " could not be run") + ", and then " + StateForAReply(app, explorer, window));
        }

        said = string.Join(". ", tried);
        return string.Empty;
    }

    /// <summary>What decides where a reply comes up, in one line: the window, its reading pane, what is selected and what is open.</summary>
    private static string StateForAReply(object app, object explorer, IntPtr window)
    {
        object? selection = null;
        object? inspectors = null;
        try
        {
            selection = ((dynamic)explorer).Selection;
            inspectors = ((dynamic)app).Inspectors;
            object? selected = selection;
            object? open = inspectors;
            return "minimized=" + NativeWindows.IsIconic(window)
                + ", in front=" + (TestWin32.GetForegroundWindow() == window)
                + ", reading pane=" + Said(() => ((dynamic)explorer).IsPaneVisible(ReadingPane))
                + ", selected=" + Said(() => ((dynamic)selected!).Count)
                + ", Reply enabled=" + Said(() => OfTheRibbon(explorer, bars => (bool)bars.GetEnabledMso("Reply")))
                + ", item windows=" + Said(() => ((dynamic)open!).Count)
                + ", windows: " + string.Join(" | ", Q149Native.DescribeVisibleOutlookWindows());
        }
        finally
        {
            Release(inspectors);
            Release(selection);
        }
    }

    /// <summary>What Outlook answers, as text; what it said against the question when it does not.</summary>
    private static string Said(Func<object?> read)
    {
        try
        {
            return Convert.ToString(read(), CultureInfo.InvariantCulture) ?? "nothing";
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return ex.GetType().Name;
        }
    }

    private static bool OfTheRibbon(object explorer, Func<dynamic, bool> work)
    {
        object? bars = null;
        try
        {
            bars = ((dynamic)explorer).CommandBars;
            return work(bars!);
        }
        finally
        {
            Release(bars);
        }
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the reply in a main window's reading pane, its mail and its Word document, after
    /// the same checks as <see cref="WorkInOpenDraft"/>. False when there is none.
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
    /// Runs <paramref name="work"/> on every compose window whose mail carries the tag and this run's marker: its
    /// inspector, its mail and its window. For a draft without a known EntryID, because nobody saved it or because it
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
    /// Ends what <see cref="ReplyInReadingPane"/> began: takes a reply out of the reading pane, closes every compose
    /// window with a mail of this run without saving, and lets the main window show what it showed before.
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

    /// <summary>Refuses a mail that is in another store. One that was never saved is nowhere yet, and passes.</summary>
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
    /// Runs <paramref name="work"/> on the open compose window that shows the draft with <paramref name="entryIdHex"/>
    /// in <paramref name="storeDisplayName"/>, after the check that its subject carries both the tag and this run's
    /// marker. Default when no open window shows it.
    /// </summary>
    private static T? WithOpenDraft<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object, T> work)
    {
        return WithOpenStore<T?>(storeDisplayName, "the open draft", (app, _, store) =>
        {
            object? inspectors = null;
            try
            {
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
            }
        });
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

    /// <summary>
    /// The one way into a store: Outlook, its session and the store of that name, on a thread of its own for as long as
    /// <paramref name="work"/> takes, and released after it. It does not check which mail <paramref name="work"/> may
    /// touch; each helper checks tag and marker itself.
    /// </summary>
    /// <param name="purpose">What the store is opened for, as the message names it when the store is not there.</param>
    private static T WithStore<T>(string storeDisplayName, string purpose, Func<dynamic, dynamic, T> work, TimeSpan? budget = null) =>
        RunSta(() => WithOpenStore(storeDisplayName, purpose, (_, ns, store) => work((object)ns, (object)store)), budget);

    /// <summary><see cref="WithStore"/> on the calling thread, which also hands over Outlook itself.</summary>
    private static T WithOpenStore<T>(string storeDisplayName, string purpose, Func<dynamic, dynamic, dynamic, T> work)
    {
        dynamic app = CreateOutlookApplication();
        dynamic? ns = null;
        dynamic? stores = null;
        object? store = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            stores = ns.Stores;
            store = FindStore(stores, storeDisplayName)
                ?? throw new InvalidOperationException("Store not found for " + purpose + ".");
            return work((object)app, (object)ns, store);
        }
        finally
        {
            Release(store);
            Release(stores);
            Release(ns);
            Release(app);
        }
    }

    /// <summary>
    /// Runs <paramref name="work"/> on an STA thread of its own and waits for it. A caller that is an STA thread itself
    /// waits for an event and not with <see cref="Thread.Join(TimeSpan)"/>: in a Join under .NET 11 it serves no calls
    /// to its own COM objects. A garbage collection during the wait then cannot release those objects, no other thread
    /// can end, and the caller waits out its whole time for work that is done.
    /// </summary>
    internal static T RunSta<T>(Func<T> work, TimeSpan? budget = null)
    {
        TimeSpan join = budget ?? DefaultStaBudget;
        T result = default!;
        Exception? failure = null;
        ManualResetEvent done = new(false); // not disposed: work that ends after its time still sets it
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

            done.Set();
        })
        {
            IsBackground = true,
            Name = "OutlookAI.TestMailer.Sta",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA ? !done.WaitOne(join) : !thread.Join(join))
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

/// <summary>What Outlook's own signature engine gave
/// (<see cref="LiveOutlookTestMailer.ReadSignatureEngine"/>).</summary>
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
/// What Outlook itself put in a compose window (<see cref="LiveOutlookTestMailer.ReadOutlookOwnSignature"/>): the
/// signature region and the text, the account that sends and for whom (<c>SentOnBehalfOfName</c>), the state of the
/// Signature button, null with <see cref="SignatureMenuError"/> where it could not be read, and Word's view of the
/// signatures.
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
    string? OnBehalfOf = null)
{
    /// <summary>A reading that failed, and why.</summary>
    public static OutlookOwnSignatureReading Failed(OutlookComposeKind kind, string? sendingAccount, string error)
    {
        return new OutlookOwnSignatureReading(
            kind, sendingAccount, false, null, null, null, null, null,
            new OutlookSignatureEngineView(null, null, Array.Empty<string>(), "not read"), error);
    }
}

/// <summary>
/// What <see cref="LiveOutlookTestMailer.FileTaggedItemInNewTestFolder"/> did: whether Outlook made the folder, its
/// name and the item's new EntryID; or Outlook's refusal, with the item left where it was.
/// </summary>
public sealed record TestFolderFiling(
    bool FolderCreated, string? FolderName, string? FolderEntryId, string? NewItemEntryId, string? Error);

/// <summary>
/// One attachment for <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/>: a file
/// (<paramref name="Path"/>, whose name becomes the attachment's), with a <paramref name="DisplayName"/> if wanted; or
/// a mail of this run in the same store (<paramref name="EmbeddedEntryId"/>), which Outlook names after its subject.
/// </summary>
public sealed record NamedAttachment(string? Path, string? DisplayName = null, string? EmbeddedEntryId = null)
{
    /// <summary>What was asked for, for the test's output.</summary>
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

/// <summary>What one named attachment holds after the save.</summary>
public sealed record NamedAttachmentReading(string Requested, string? StoredFileName, string? StoredDisplayName, string? Error);

/// <summary>The draft <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/> saved, and what each attachment holds.</summary>
public sealed record NamedAttachmentDraft(string EntryId, IReadOnlyList<NamedAttachmentReading> Attachments);

/// <summary>
/// What <see cref="LiveOutlookTestMailer.ReadStoreIdentity"/> read of a store: its <c>StoreID</c>, file, Exchange type,
/// root folder's ID and the binary properties as hex. A property that the store does not keep is null, with Outlook's
/// error in <see cref="PropertyErrors"/>.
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
/// What <see cref="LiveOutlookTestMailer.ReadFolderIdentity"/> read of a folder: its IDs, its name and path, the binary
/// properties as hex (null when it has none), and whether <c>GetFolderFromID</c> also opened it without the store's ID
/// and from the ID in lower case.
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

/// <summary>One folder of <see cref="LiveOutlookTestMailer.ListFolderIdentities"/>.</summary>
public sealed record FolderListing(
    string EntryId, string Name, string FolderPath, int Depth, int ItemCount, string? FirstItemEntryId);

/// <summary>
/// What a change of a test folder did to its ID: the ID it was changed by, the one that the same object gave
/// afterwards, the one found afterwards, and the name; or the refusal.
/// </summary>
public sealed record TestFolderChange(
    string EntryIdBefore, string? EntryIdOnSameObject, string? EntryIdAfter, string? Name, string? Error);

/// <summary>What <see cref="LiveOutlookTestMailer.ReadFormFacts"/> reads of a mail.</summary>
/// <param name="MessageClass">Its message class.</param>
/// <param name="Form">What it carries of a custom form.</param>
/// <param name="BodyFormat">Outlook's <c>BodyFormat</c>: 1 plain text, 2 HTML, 3 rich text.</param>
public sealed record MailFormFacts(string MessageClass, FormPropertyReading Form, int BodyFormat);

/// <summary>What a tagged draft's open compose window holds
/// (<see cref="LiveOutlookTestMailer.ReadOpenDraft"/>).</summary>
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
/// (<see cref="LiveOutlookTestMailer.ReplyInReadingPane"/>). <c>Begun</c> is the way that brought the reply there.
/// </summary>
internal sealed record ReadingPaneReply(IntPtr Window, string FolderId, string FolderStoreId, bool HadReadingPane, string Begun);
