// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Contacts;

namespace OutlookAI.Core.Com
{
    // The half of the contact operations that writes: a contact, or the copy of one.
    public sealed partial class OutlookComSession
    {
        internal sealed partial class ContactWork
        {
            /// <summary><c>OlItemType</c>: what <c>Items.Add</c> makes.</summary>
            private const int OlContactItem = 2;
            private const int OlDistributionListItem = 7;
            private const int OlAppointmentItem = 1;

            /// <summary>The three e-mail addresses of a contact, each with the field of the name Outlook shows with it.</summary>
            private static readonly (string Address, string ShownName)[] EmailAddresses =
            {
                ("Email1Address", "Email1DisplayName"), ("Email2Address", "Email2DisplayName"), ("Email3Address", "Email3DisplayName"),
            };

            /// <summary>The two days Outlook puts in a calendar, each with the property that holds the id of the appointment it made.</summary>
            private static readonly (string Field, string Link)[] Days =
            {
                ("Birthday", AddressProperty + "804D0102"), ("Anniversary", AddressProperty + "804E0102"),
            };

            /// <summary>Copies the contact with this id to files.</summary>
            internal ComContactCopy? Copy(string entryId, string? storeId, string directory, string name, out string? error)
            {
                object? item = null;
                object? photo = null;
                try
                {
                    error = OpenContact(entryId, storeId, out item, out bool isGroup);
                    if (error != null)
                    {
                        return null;
                    }

                    photo = OpenPhoto(item!, out _);
                    return ContactCopyFiles.Save(item!, ReadFormattedNotes(item!), photo, directory, name);
                }
                catch (Exception ex) when (IsComCallFailure(ex) || ex is IOException || ex is UnauthorizedAccessException)
                {
                    error = ComErrorTokens.With(ContactErrorTokens.CopyFailed, DescribeComFailure(ex));
                    return null;
                }
                finally
                {
                    Release(photo);
                    Release(item);
                }
            }

            /// <summary>The notes with their formatting; null when there are none.</summary>
            private static byte[]? ReadFormattedNotes(object item)
            {
                return string.IsNullOrEmpty((string?)((dynamic)item).Body)
                    ? null
                    : BinaryValue((object?)((dynamic)item).RTFBody) ?? throw new COMException("Outlook does not give the notes with their formatting.");
            }

            /// <summary>Creates a contact, or a group when the values name one, in the folder with this id.</summary>
            internal ComContact? Create(string folderEntryId, IReadOnlyDictionary<string, string> values, out string? savedEntryId, out string? error)
            {
                savedEntryId = null;
                bool isGroup = values.ContainsKey(ContactFields.GroupName);
                error = CheckValues(values, isGroup, out Dictionary<string, object> writes);
                if (error != null)
                {
                    return null;
                }

                object? folder = null;
                object? items = null;
                object? item = null;
                string? storeId = null;
                WriteStage stage = WriteStage.Before;
                try
                {
                    folder = OpenFolderToWrite(folderEntryId, out error);
                    if (folder == null)
                    {
                        return null;
                    }

                    storeId = StoreIdOf(folder);
                    items = ((dynamic)folder).Items;
                    item = ((dynamic)items!).Add(isGroup ? OlDistributionListItem : OlContactItem);
                    error = SetFields(item!, writes);
                    if (error != null)
                    {
                        return null;
                    }

                    stage = WriteStage.Under;
                    ((dynamic)item!).Save();
                    stage = WriteStage.Done;
                    savedEntryId = (string)((dynamic)item!).EntryID;
                    KeepShownNames(item!, writes);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(stage, ex);
                    return null;
                }
                finally
                {
                    Release(item);
                    Release(items);
                    Release(folder);
                }

                return ReadBack(savedEntryId, storeId, out error);
            }

            /// <summary>Sets these fields of the contact with this id.</summary>
            internal ComContact? Change(
                string entryId, string? storeId, DateTime? expectedModifiedUtc, IReadOnlyDictionary<string, string> values, out string? error)
            {
                object? item = null;
                object? folder = null;
                WriteStage stage = WriteStage.Before;
                try
                {
                    error = OpenToWrite(entryId, storeId, expectedModifiedUtc, out item, out bool isGroup, out folder);
                    if (error != null)
                    {
                        return null;
                    }

                    error = CheckValues(values, isGroup, out Dictionary<string, object> writes) ?? SetFields(item!, writes);
                    if (error != null)
                    {
                        // Outlook can give the very item a window shows, and then the fields it took stand there as edits nobody saved.
                        object contact = item!;
                        if (ComErrorTokens.TryRead(error, ContactErrorTokens.FieldRefused, out string field) && IsOpenWithUnsavedEdits((string)((dynamic)contact).EntryID))
                        {
                            error = ComErrorTokens.With(ContactErrorTokens.FieldRefusedInWindow, field);
                        }

                        return null;
                    }

                    stage = WriteStage.Under;
                    ((dynamic)item!).Save();
                    stage = WriteStage.Done;
                    KeepShownNames(item!, writes);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(stage, ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                    Release(item);
                }

                return ReadBack(entryId, storeId, out error);
            }

            /// <summary>Moves the contact with this id to a contacts folder, or deletes it, and then its days in the calendar when asked.</summary>
            internal ComContact? Move(
                string entryId, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? savedEntryId, out string? error,
                bool withDays = false)
            {
                savedEntryId = null;
                object? item = null;
                object? folder = null;
                object? target = null;
                try
                {
                    error = OpenToWrite(entryId, storeId, expectedModifiedUtc, out item, out bool isGroup, out folder);
                    if (error != null)
                    {
                        return null;
                    }

                    if (targetFolderEntryId == null)
                    {
                        return Delete(ref item, entryId, isGroup, folder!, withDays && !isGroup, out savedEntryId, out error);
                    }

                    target = OpenFolderToWrite(targetFolderEntryId, out error);
                    if (target == null)
                    {
                        return null;
                    }

                    if (SameId(TryReadFolderEntryId(target), TryReadFolderEntryId(folder!)))
                    {
                        error = ContactErrorTokens.AlreadyInTargetFolder;
                        return null;
                    }

                    return MoveInto(ref item, entryId, isGroup, folder!, target, out savedEntryId, out error);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(WriteStage.Before, ex);
                    return null;
                }
                finally
                {
                    Release(target);
                    Release(folder);
                    Release(item);
                }
            }

            /// <summary>Makes a contact again in the folder with this id from Outlook's own file of it.</summary>
            internal ComContact? Restore(string messageFile, string folderEntryId, out string? savedEntryId, out string? error)
            {
                savedEntryId = null;
                if (!ContactCopyFiles.IsOfCopy(messageFile, ContactCopyFiles.MessageEnding))
                {
                    throw new ArgumentException("A contact is made again only from a file of its copy.", nameof(messageFile));
                }

                object? folder = null;
                object? item = null;
                string? storeId;
                WriteStage stage = WriteStage.Before;
                try
                {
                    folder = OpenFolderToWrite(folderEntryId, out error);
                    if (folder == null)
                    {
                        return null;
                    }

                    // As a template: Outlook 16.0.17932 opens such a file too, but refuses to move or save what it
                    // opened.
                    storeId = StoreIdOf(folder);
                    item = ((dynamic)_application).CreateItemFromTemplate(messageFile, folder);
                    object contact = item!;
                    if (!IsContact(contact, out bool isGroup))
                    {
                        error = ContactErrorTokens.NotAContact;
                        return null;
                    }

                    // Only its save puts it somewhere, and that may never be in another mailbox than it came from.
                    if (!SameId(TryReadFolderOf(contact)?.EntryId, TryReadFolderEntryId(folder)))
                    {
                        error = ComErrorTokens.With(ContactErrorTokens.NotWritten, "it would go to another folder");
                        return null;
                    }

                    Dictionary<string, object> shownNames = isGroup
                        ? new Dictionary<string, object>()
                        : EmailAddresses.ToDictionary(e => e.ShownName, e => InvokeByName(contact, e.ShownName, BindingFlags.GetProperty) ?? string.Empty);
                    stage = WriteStage.Under;
                    ((dynamic)contact).Save();
                    stage = WriteStage.Done;
                    savedEntryId = (string)((dynamic)contact).EntryID;
                    KeepShownNames(contact, shownNames);
                    if (!isGroup)
                    {
                        KeepDays(contact, null, cameBack: true);
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(stage, ex);
                    return null;
                }
                finally
                {
                    Release(item);
                    Release(folder);
                }

                return ReadBack(savedEntryId, storeId, out error);
            }

            /// <summary>
            /// Deletes an item that is open, as a person does in Outlook, and reads it back where that put it. A move
            /// to Deleted Items is no delete: Outlook makes a mail of a contact that is moved to a folder for mail.
            /// </summary>
            private ComContact? Delete(
                ref object? item, string entryId, bool isGroup, object folder, bool withDays, out string? savedEntryId, out string? error)
            {
                savedEntryId = null;
                object? store = null;
                object? ownStore = null;
                object? deletedItems = null;
                object? ownDeletedItems = null;
                List<(string EntryId, string? StoreId)> there = new List<(string EntryId, string? StoreId)>();
                WriteStage stage = WriteStage.Before;
                try
                {
                    store = ((dynamic)folder).Store;
                    deletedItems = OpenDeletedItems(store!, folder, out error);
                    if (deletedItems == null)
                    {
                        return null;
                    }

                    // What is deleted in somebody else's mailbox Outlook can put in the user's own Deleted Items.
                    ownStore = ((dynamic)_session).DefaultStore;
                    ownDeletedItems = OpenDeletedItems(ownStore!, null, out _);
                    List<object> places = new List<object> { deletedItems };
                    if (ownDeletedItems != null && !SameId(TryReadFolderEntryId(ownDeletedItems), TryReadFolderEntryId(deletedItems)))
                    {
                        places.Add(ownDeletedItems);
                    }

                    string filter = "@SQL=(\"http://schemas.microsoft.com/mapi/proptag/0x001A001E\" like '" + (isGroup ? Groups : Contacts)[0] + "%')";
                    HashSet<string> before = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    places.ForEach(place => ReadItemIds(place, before, filter));
                    object contact = item!;
                    List<string?> days = withDays ? Days.Select(d => TryGetPropertyBinaryHex(contact, d.Link)).ToList() : new List<string?>();
                    stage = WriteStage.Under;
                    ((dynamic)contact).Delete();
                    stage = WriteStage.Done;
                    days.ForEach(DeleteDay);
                    foreach (object place in places)
                    {
                        HashSet<string> now = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        ReadItemIds(place, now, filter);
                        there.AddRange(now.Except(before, StringComparer.OrdinalIgnoreCase).Select(id => (id, StoreIdOf(place))));
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    if (stage != WriteStage.Under)
                    {
                        error = Failure(stage, ex);
                        return null;
                    }

                    savedEntryId = FindAfterFailure(ref item, entryId, folder, deletedItems!, ex, out error);
                    return savedEntryId == null ? null : ReadBack(savedEntryId, StoreIdOf(deletedItems!), out error);
                }
                finally
                {
                    Release(ownDeletedItems);
                    Release(deletedItems);
                    Release(ownStore);
                    Release(store);
                }

                if (there.Count == 1)
                {
                    savedEntryId = there[0].EntryId;
                    return ReadBack(savedEntryId, there[0].StoreId, out error);
                }

                savedEntryId = null;
                error = ComErrorTokens.With(ContactErrorTokens.WrittenUnreadable, "it cannot be told which one in Deleted Items it is");
                return null;
            }

            /// <summary>
            /// Moves an item that is open into a folder, and reads it back there under its new id. To another mailbox
            /// Outlook copies it and then deletes it, so a failure can leave it in both. That is said, and neither is
            /// touched.
            /// </summary>
            private ComContact? MoveInto(
                ref object? item, string entryId, bool isGroup, object folder, object target, out string? savedEntryId, out string? error)
            {
                savedEntryId = null;
                string? storeId = StoreIdOf(target);
                bool toAnotherMailbox = !SameId(storeId, StoreIdOf(folder));
                long? held = toAnotherMailbox ? TryCountItems(target) : null;
                object? moved = null;
                try
                {
                    moved = ((dynamic)item!).Move(target);
                    savedEntryId = (string)((dynamic)moved!).EntryID;
                    if (!isGroup)
                    {
                        KeepDays(moved, toAnotherMailbox ? StoreIdOf(folder) : null, cameBack: (int)((dynamic)folder).DefaultItemType != OlContactItem);
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    if (moved != null)
                    {
                        error = Failure(WriteStage.Done, ex);
                        return null;
                    }

                    savedEntryId = FindAfterFailure(ref item, entryId, folder, target, ex, out error);
                    if (savedEntryId == null)
                    {
                        if (toAnotherMailbox && ComErrorTokens.TryRead(error, ContactErrorTokens.NotMoved, out string failure))
                        {
                            long? now = TryCountItems(target);
                            error = held == null || now == null ? failure
                                : now > held ? ComErrorTokens.With(ContactErrorTokens.InBothMailboxes, failure)
                                : error;
                        }

                        return null;
                    }
                }
                finally
                {
                    Release(moved);
                }

                return ReadBack(savedEntryId, storeId, out error);
            }

            /// <summary>
            /// Puts the birthday and the anniversary of a contact in the calendar of the mailbox it is in now. Both are
            /// emptied and set again, which has Outlook make them there, and then the ones of the mailbox it left are
            /// deleted by their id: Outlook 16.0.17932 leaves those behind, does not always find them itself, and can
            /// have them in both calendars once the contact is back. One of a contact that came back is also set again
            /// when no calendar has it. Any other stays as it is: nobody can tell whose it is, or the user took it out.
            /// When Outlook refuses this, the contact was moved all the same, and what is read back says which day it
            /// lost.
            /// </summary>
            private void KeepDays(object contact, string? leftStoreId, bool cameBack)
            {
                try
                {
                    List<(string Field, object Day, string? Left)> days = new List<(string Field, object Day, string? Left)>();
                    foreach ((string field, string link) in Days)
                    {
                        string? entryId = TryGetPropertyBinaryHex(contact, link);
                        object? appointment = OpenDay(entryId, out string? storeId);
                        Release(appointment);
                        if ((appointment == null ? cameBack : leftStoreId != null && SameId(storeId, leftStoreId))
                            && InvokeByName(contact, field, BindingFlags.GetProperty) is DateTime day && ContactFieldText.IsDate(day))
                        {
                            days.Add((field, day, entryId));
                        }
                    }

                    if (days.Count > 0)
                    {
                        days.ForEach(d => InvokeByName(contact, d.Field, BindingFlags.SetProperty, ContactFieldText.NoDate));
                        ((dynamic)contact).Save();
                        days.ForEach(d => InvokeByName(contact, d.Field, BindingFlags.SetProperty, d.Day));
                        ((dynamic)contact).Save();
                        days.ForEach(d => DeleteDay(d.Left));
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
            }

            /// <summary>Deletes the appointment of a day, to Deleted Items. One that Outlook refuses to delete stays, as after any delete.</summary>
            private void DeleteDay(string? entryId)
            {
                object? appointment = OpenDay(entryId, out _);
                try
                {
                    ((dynamic?)appointment)?.Delete();
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
                finally
                {
                    Release(appointment);
                }
            }

            /// <summary>The appointment with this id and its mailbox, the caller's to release; null when no calendar has it.</summary>
            private object? OpenDay(string? entryId, out string? storeId)
            {
                storeId = null;
                object? appointment = null;
                object? folder = null;
                bool inCalendar = false;
                try
                {
                    appointment = entryId == null ? null : OpenItem(_session, entryId, null);
                    folder = ((dynamic?)appointment)?.Parent;
                    inCalendar = folder != null && (int)((dynamic)folder).DefaultItemType == OlAppointmentItem;
                    storeId = inCalendar ? StoreIdOf(folder!) : null;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
                finally
                {
                    Release(folder);
                    if (!inCalendar)
                    {
                        Release(appointment);
                    }
                }

                return inCalendar ? appointment : null;
            }

            /// <summary>How many items a folder holds; null when it does not say.</summary>
            private static long? TryCountItems(object folder)
            {
                try
                {
                    return ReadFolderFacts(folder).Items;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return null;
                }
            }

            /// <summary>
            /// The id an item has in the target when its move or delete worked in spite of a failure. Null, with what
            /// is known of it, when it is not seen there (<see cref="FindAfterFailedMove"/>). Outlook can go on showing
            /// an item that is still held as it was, so this one is let go of first.
            /// </summary>
            private string? FindAfterFailure(ref object? item, string entryId, object folder, object target, Exception failure, out string? error)
            {
                Release(item);
                item = null;
                return FindAfterFailedMove(_session, entryId, StoreIdOf(folder), TryReadFolderEntryId(folder), TryReadFolderEntryId(target), failure, out error);
            }

            /// <summary>Reads what was just written, under the id it has now. A contact that does not read back was written all the same.</summary>
            private ComContact? ReadBack(string entryId, string? storeId, out string? error)
            {
                ComContact? read = null;
                try
                {
                    read = Read(entryId, storeId, out error);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = DescribeComFailure(ex);
                }

                error = read != null ? null : ComErrorTokens.With(ContactErrorTokens.WrittenUnreadable, error);
                return read;
            }

            /// <summary>How far a write is: whether the one call that writes was made, and whether it came back.</summary>
            private enum WriteStage
            {
                Before,
                Under,
                Done,
            }

            /// <summary>What a failed call says, by how far the write was.</summary>
            private static string Failure(WriteStage stage, Exception failure)
            {
                string described = DescribeComFailure(failure);
                switch (stage)
                {
                    case WriteStage.Before:
                        return ComErrorTokens.With(ContactErrorTokens.NotWritten, described);
                    case WriteStage.Under:
                        return described;
                    default:
                        return ComErrorTokens.With(ContactErrorTokens.WrittenUnreadable, described);
                }
            }

            // -------------------------------------------------------------- what may be written to

            /// <summary>
            /// Opens the contact with this id and the folder it is in for a write, or says why nothing may be written. What was opened
            /// comes back either way, for the caller to release.
            /// </summary>
            private string? OpenToWrite(
                string entryId, string? storeId, DateTime? expectedModifiedUtc, out object? item, out bool isGroup, out object? folder)
            {
                folder = null;
                string? refusal = OpenContact(entryId, storeId, out item, out isGroup);
                if (refusal != null)
                {
                    return refusal;
                }

                object contact = item!;
                folder = ((dynamic)contact).Parent;
                if (ReadFolderFacts(folder!).Hidden)
                {
                    return ContactErrorTokens.HiddenFolder;
                }

                // Two times that do not read are no sign that nothing changed.
                DateTime? changed = Mark(ComSpecialFolderStore.ReadProperty(contact, LastChangeColumn).Value);
                if (changed == null)
                {
                    return ContactErrorTokens.LastChangeUnreadable;
                }

                if (changed != Mark(expectedModifiedUtc))
                {
                    return ContactErrorTokens.ChangedSince;
                }

                return IsOpenWithUnsavedEdits((string)((dynamic)contact).EntryID) ? ContactErrorTokens.OpenWithUnsavedEdits : null;
            }

            /// <summary>
            /// Whether a window shows the item with this id and holds edits of it that are not saved. Also when a window does not say
            /// what it shows, because it can be this item.
            /// </summary>
            private bool IsOpenWithUnsavedEdits(string entryId)
            {
                return FindInspector(
                    _application, (_, shown) => SameId((string?)((dynamic)shown).EntryID, entryId) && !(bool)((dynamic)shown).Saved, unreadCounts: true);
            }

            /// <summary>The contacts folder with this id when a contact may go into it, the caller's to release; null with why not.</summary>
            private object? OpenFolderToWrite(string folderEntryId, out string? error)
            {
                object? folder = OpenContactsFolder(folderEntryId, ContactErrorTokens.TargetNotAContactsFolder, out FolderFacts? facts, out error);
                if (folder == null || !facts!.Hidden)
                {
                    return folder;
                }

                Release(folder);
                error = ContactErrorTokens.HiddenFolder;
                return null;
            }

            /// <summary>
            /// The Deleted Items of a mailbox, the caller's to release. Null with why nothing in <paramref name="folder"/> can be
            /// deleted into it: a mailbox without one gets none made, and what is in it already would be deleted for good.
            /// </summary>
            private object? OpenDeletedItems(object store, object? folder, out string? error)
            {
                string? storeId = StoreIdOf(store);
                ComSpecialFolderStore special = new ComSpecialFolderStore(store, _session, storeId);
                DefaultFolderResolution found = SpecialFolderGuards.DeletedItems(special, out string? entryId);
                bool? inIt = found == DefaultFolderResolution.Resolved && folder != null
                    ? SpecialFolderGuards.IsOrIsUnder(special, folder, null, entryId!)
                    : false;
                if (inIt == true)
                {
                    error = ContactErrorTokens.AlreadyInTargetFolder;
                    return null;
                }

                object? deletedItems = found == DefaultFolderResolution.Resolved && inIt == false ? OpenFolderByEntryId(_session, entryId!, storeId) : null;
                error = deletedItems != null ? null
                    : found == DefaultFolderResolution.Absent ? ContactErrorTokens.NoDeletedItems
                    : ContactErrorTokens.DeletedItemsUnreadable;
                return deletedItems;
            }

            /// <summary>The id of a mailbox, or of the one a folder is in; null when it does not read.</summary>
            private static string? StoreIdOf(object storeOrFolder) => TryGetString(() => (string?)((dynamic)storeOrFolder).StoreID);

            // -------------------------------------------------------------- fields

            /// <summary>
            /// Every value as what Outlook takes, before anything is set, or the refusal of the first that has no place
            /// here: a name that is no field of this kind of contact, a field that is only read, or a text that is no
            /// value of its field.
            /// </summary>
            private static string? CheckValues(IReadOnlyDictionary<string, string> values, bool isGroup, out Dictionary<string, object> writes)
            {
                writes = new Dictionary<string, object>(StringComparer.Ordinal);
                foreach (KeyValuePair<string, string> given in values)
                {
                    object value = given.Value;
                    bool possible;
                    switch (given.Key)
                    {
                        case ContactFields.Photo:
                            possible = !isGroup;
                            break;
                        case ContactFields.NotesFile:
                            possible = ContactCopyFiles.IsOfCopy(given.Value, ContactCopyFiles.NotesEnding);
                            break;
                        default:
                            ContactField? field = ContactFields.Find(given.Key);
                            possible = field != null && field.Name == given.Key && field.Writable && Has(isGroup, field)
                                && ContactFieldText.TryToOutlook(field, given.Value, out value);
                            break;
                    }

                    if (!possible)
                    {
                        return ComErrorTokens.With(ContactErrorTokens.FieldRefused, given.Key);
                    }

                    writes.Add(given.Key, value);
                }

                // Outlook leaves the name behind when the address goes.
                foreach ((string address, string shownName) in EmailAddresses)
                {
                    if (writes.TryGetValue(address, out object? text) && (string)text == string.Empty && !writes.ContainsKey(shownName))
                    {
                        writes.Add(shownName, string.Empty);
                    }
                }

                return null;
            }

            /// <summary>
            /// Sets the names that were asked for once more on the saved contact. When Outlook saves a new e-mail
            /// address, it makes the name shown with it itself, over one that was set at the same time. When Outlook
            /// refuses this, the contact is written all the same, and what is read back says which name it has.
            /// </summary>
            private static void KeepShownNames(object item, IReadOnlyDictionary<string, object> writes)
            {
                try
                {
                    bool set = false;
                    foreach ((_, string shownName) in EmailAddresses)
                    {
                        if (writes.TryGetValue(shownName, out object? asked) && (string)asked != string.Empty
                            && !Equals(InvokeByName(item, shownName, BindingFlags.GetProperty), asked))
                        {
                            InvokeByName(item, shownName, BindingFlags.SetProperty, asked);
                            set = true;
                        }
                    }

                    if (set)
                    {
                        ((dynamic)item).Save();
                    }
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
            }

            /// <summary>
            /// Sets the fields in the order of <see cref="ContactFields.All"/>, then the notes with their formatting
            /// over the plain ones, and the picture. Nothing is saved. Ends at the first field Outlook refuses, and
            /// names it.
            /// </summary>
            private string? SetFields(object item, IReadOnlyDictionary<string, object> writes)
            {
                foreach (string name in ContactFields.All.Select(f => f.Name).Concat(new[] { ContactFields.NotesFile, ContactFields.Photo }))
                {
                    if (!writes.TryGetValue(name, out object? value))
                    {
                        continue;
                    }

                    try
                    {
                        SetField(item, name, value);
                    }
                    catch (Exception ex) when (IsComCallFailure(ex) || ex is IOException || ex is UnauthorizedAccessException)
                    {
                        string field = name == ContactFields.NotesFile ? "Body" : name;
                        return ComErrorTokens.With(ContactErrorTokens.FieldRefused, field + " (" + DescribeComFailure(ex) + ")");
                    }
                }

                return null;
            }

            private void SetField(object item, string name, object value)
            {
                switch (name)
                {
                    case ContactFields.Photo:
                        SetPhoto(item, (string)value);
                        return;
                    case ContactFields.NotesFile:
                        FormattedNotes.Set(item, ContactCopyFiles.ReadNotes((string)value));
                        return;
                    case ContactFields.Members:
                        SetMembers(item, (string[])value);
                        return;
                }

                if (value is string[] texts)
                {
                    // By its MAPI name a list keeps a comma inside a text. Outlook takes only the categories there, and no empty list;
                    // by its own name it cuts every other list at each comma.
                    if (texts.Length > 0 && name == "Categories")
                    {
                        ComObjects.SetProperty(item, MapiNames[name], texts);
                        return;
                    }

                    value = string.Join(", ", texts);
                }

                InvokeByName(item, name, BindingFlags.SetProperty, value);
            }

            /// <summary>Gives a contact the picture in a file, in the place of the one it has, or takes its picture away.</summary>
            private static void SetPhoto(object contact, string path)
            {
                if (path.Length > 0)
                {
                    ((dynamic)contact).AddPicture(path);
                }
                else if ((bool)((dynamic)contact).HasPicture)
                {
                    ((dynamic)contact).RemovePicture();
                }
            }

            /// <summary>
            /// Makes these the members of a group. Who is not among them goes, who is new comes, and the others are not
            /// touched, so that a member that points at a contact goes on doing so.
            /// </summary>
            private void SetMembers(object group, string[] wanted)
            {
                HashSet<string> keep = new HashSet<string>(wanted.Select(m => ContactValues.MemberKey(m, out _)), StringComparer.OrdinalIgnoreCase);
                List<string> present = MembersOf(group).Select(MemberKey).ToList();
                for (int i = present.Count; i >= 1; i--)
                {
                    if (!keep.Contains(present[i - 1]))
                    {
                        object? gone = null;
                        try
                        {
                            gone = ((dynamic)group).GetMember(i);
                            ((dynamic)group).RemoveMember(gone);
                        }
                        finally
                        {
                            Release(gone);
                        }
                    }
                }

                HashSet<string> there = new HashSet<string>(present, StringComparer.OrdinalIgnoreCase);
                foreach (string member in wanted.Where(m => there.Add(ContactValues.MemberKey(m, out _))))
                {
                    AddMember(group, member);
                }
            }

            private void AddMember(object group, string member)
            {
                object? recipient = null;
                try
                {
                    ContactValues.MemberKey(member, out bool canBeAdded);
                    if (!canBeAdded)
                    {
                        throw new ArgumentException("A new member needs an e-mail address.", nameof(member));
                    }

                    recipient = ((dynamic)_session).CreateRecipient(member);
                    if (!(bool)((dynamic)recipient!).Resolve())
                    {
                        throw new ArgumentException("Outlook does not take this address.", nameof(member));
                    }

                    ((dynamic)group).AddMember(recipient);
                }
                finally
                {
                    Release(recipient);
                }
            }
        }
    }
}
