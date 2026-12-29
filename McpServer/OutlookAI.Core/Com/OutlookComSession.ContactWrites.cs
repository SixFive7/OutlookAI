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

            /// <summary>The three e-mail addresses of a contact, each with the field of the name Outlook shows with it.</summary>
            private static readonly (string Address, string ShownName)[] EmailAddresses =
            {
                ("Email1Address", "Email1DisplayName"), ("Email2Address", "Email2DisplayName"), ("Email3Address", "Email3DisplayName"),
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

            /// <summary>Moves the contact with this id to a contacts folder, or to the Deleted Items of its own mailbox.</summary>
            internal ComContact? Move(string entryId, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? error)
            {
                object? item = null;
                object? folder = null;
                object? target = null;
                try
                {
                    error = OpenToWrite(entryId, storeId, expectedModifiedUtc, out item, out _, out folder);
                    if (error != null)
                    {
                        return null;
                    }

                    target = targetFolderEntryId == null
                        ? OpenDeletedItemsOf(folder!, out error)
                        : OpenFolderToWrite(targetFolderEntryId, out error);
                    if (target == null)
                    {
                        return null;
                    }

                    if (SameId(TryReadFolderEntryId(target), TryReadFolderEntryId(folder!)))
                    {
                        error = ContactErrorTokens.AlreadyInTargetFolder;
                        return null;
                    }

                    return MoveInto(item!, target, out error);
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
            internal ComContact? Restore(string messageFile, string folderEntryId, out string? error)
            {
                if (!ContactCopyFiles.IsOfCopy(messageFile, ContactCopyFiles.MessageEnding))
                {
                    throw new ArgumentException("A contact is made again only from a file of its copy.", nameof(messageFile));
                }

                object? folder = null;
                object? item = null;
                try
                {
                    folder = OpenFolderToWrite(folderEntryId, out error);
                    if (folder == null)
                    {
                        return null;
                    }

                    item = ((dynamic)_session).OpenSharedItem(messageFile);
                    if (!IsContact(item!, out _))
                    {
                        error = ContactErrorTokens.NotAContact;
                        return null;
                    }

                    return MoveInto(item!, folder, out error);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(WriteStage.Before, ex);
                    return null;
                }
                finally
                {
                    Release(item);
                    Release(folder);
                }
            }

            /// <summary>Moves an item that is open into a folder, and reads it back there under its new id.</summary>
            private ComContact? MoveInto(object item, object target, out string? error)
            {
                object? moved = null;
                string movedEntryId;
                string? storeId;
                WriteStage stage = WriteStage.Before;
                try
                {
                    storeId = StoreIdOf(target);
                    stage = WriteStage.Under;
                    moved = ((dynamic)item).Move(target);
                    stage = WriteStage.Done;
                    movedEntryId = (string)((dynamic)moved!).EntryID;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = Failure(stage, ex);
                    return null;
                }
                finally
                {
                    Release(moved);
                }

                return ReadBack(movedEntryId, storeId, out error);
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

                if (Mark(ComSpecialFolderStore.ReadProperty(contact, LastChangeColumn).Value) != Mark(expectedModifiedUtc))
                {
                    return ContactErrorTokens.ChangedSince;
                }

                return IsOpenWithUnsavedEdits((string)((dynamic)contact).EntryID) ? ContactErrorTokens.OpenWithUnsavedEdits : null;
            }

            /// <summary>Whether a window shows the item with this id and holds edits of it that are not saved, or does not say.</summary>
            private bool IsOpenWithUnsavedEdits(string entryId)
            {
                return FindInspector(_application, (_, shown) =>
                {
                    if (!SameId(TryGetString(() => (string?)((dynamic)shown).EntryID), entryId))
                    {
                        return false;
                    }

                    try
                    {
                        return !(bool)((dynamic)shown).Saved;
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        return true;
                    }
                });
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
            /// The Deleted Items of the mailbox a folder is in, the caller's to release. Null with why not: a mailbox without one gets
            /// none made, and a contact there is not deleted, because that would be for good.
            /// </summary>
            private object? OpenDeletedItemsOf(object folder, out string? error)
            {
                object? store = null;
                try
                {
                    store = ((dynamic)folder).Store;
                    string? storeId = StoreIdOf(folder);
                    DefaultFolderResolution found =
                        SpecialFolderGuards.DeletedItems(new ComSpecialFolderStore(store!, _session, storeId), out string? entryId);
                    object? deletedItems = found == DefaultFolderResolution.Resolved ? OpenFolderByEntryId(_session, entryId!, storeId) : null;
                    error = deletedItems != null ? null
                        : found == DefaultFolderResolution.Absent ? ContactErrorTokens.NoDeletedItems
                        : ContactErrorTokens.DeletedItemsUnreadable;
                    return deletedItems;
                }
                finally
                {
                    Release(store);
                }
            }

            /// <summary><c>Store.StoreID</c> of the mailbox a folder is in; null when it does not read.</summary>
            private static string? StoreIdOf(object folder) => TryGetString(() => (string?)((dynamic)folder).StoreID);

            // -------------------------------------------------------------- fields

            /// <summary>
            /// Every value as what Outlook takes, before anything is set, or the refusal of the first that has no place here: a
            /// name that is no field of this kind of contact, one that is only read, and a text that is no value of its field.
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
            /// Outlook makes the name shown with an e-mail address itself when it saves a new address, over one that was set with it.
            /// So a name that was asked for is set once more on the saved contact. When Outlook refuses that, the contact is
            /// written all the same, and what is read back says which name it has.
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
            /// Sets the fields in the order of <see cref="ContactFields.All"/>, then the notes with their formatting, over the plain
            /// ones, and the picture. Nothing is saved. Ends at the first field Outlook refuses and names it.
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
                        return ComErrorTokens.With(ContactErrorTokens.FieldRefused, name + " (" + DescribeComFailure(ex) + ")");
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
                        ((dynamic)item).RTFBody = ContactCopyFiles.ReadNotes((string)value);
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
            /// Makes these the members of a group: who is not among them goes, who is new comes, and the others are not touched, so
            /// that a member which points at a contact goes on doing so.
            /// </summary>
            private void SetMembers(object group, string[] wanted)
            {
                HashSet<string> keep = new HashSet<string>(wanted.Select(KeyOf), StringComparer.OrdinalIgnoreCase);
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
                foreach (string member in wanted.Where(m => there.Add(KeyOf(m))))
                {
                    AddMember(group, member);
                }
            }

            private void AddMember(object group, string member)
            {
                object? recipient = null;
                try
                {
                    // Without an address Outlook would look the name up, and could take somebody else.
                    if (KeyOf(member).IndexOf('@') < 1)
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

            /// <summary>What a member given as text is known by, as <see cref="MemberKey"/> says it of one Outlook gives.</summary>
            private static string KeyOf(string member)
            {
                int open = member.LastIndexOf('<');
                return (open >= 0 && member.EndsWith(">", StringComparison.Ordinal) ? member.Substring(open + 1, member.Length - open - 2) : member).Trim();
            }
        }
    }
}
