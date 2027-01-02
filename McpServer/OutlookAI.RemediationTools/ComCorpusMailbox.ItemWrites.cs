// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// How one item is written: created, dated, flagged, addressed and given attachments. The build and the probes
// share it, so a probe proves the write path the build uses.
public static partial class ComCorpusMailbox
{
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
                throw new InvalidOperationException("No way of writing a date works on this store, so no dated item can be made in it.");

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
}
