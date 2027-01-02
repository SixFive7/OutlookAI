// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Reading contacts: <c>list_contacts</c> and <c>read_contacts</c>. Nothing here finds doubles, ranks or decides: the
    /// assistant reads the values and does that itself. The changes are in <c>MailService.ContactChanges.cs</c>.
    /// </summary>
    public sealed partial class MailService
    {
        /// <summary>
        /// The characters after which an answer with contacts ends. The apps cut off an answer of more than about
        /// 25,000 tokens, and a token of names, numbers and ids is a little over two characters.
        /// </summary>
        internal const int ContactAnswerChars = 50000;

        private const string ContactsNotReadAdvice =
            "What notRead names was not read. Tell the user so, and call no contact missing because it is not in this answer.";

        /// <summary>The short id of each contact given out, by its entry id. The id itself is with those of the mails, in <c>_hits</c>.</summary>
        private readonly ConcurrentDictionary<string, string> _contactIds =
            new ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// How long the contacts of a list are kept for the pages after its first. A contact that was changed since is refused by its
        /// mark when it is written.
        /// </summary>
        private static readonly TimeSpan ContactListKept = TimeSpan.FromMinutes(5);

        /// <summary>The list whose next page was not asked yet; null when there is none, or when contacts were changed since.</summary>
        private volatile ContactList? _contactList;

        /// <summary>
        /// The contacts that fit <paramref name="filter"/>, per folder: of the folder <paramref name="folderId"/>, of the
        /// mailbox <paramref name="storeId"/>, or of every mailbox. A page starts at <paramref name="offset"/> and ends by the
        /// size of the answer. Outlook is asked once for all pages.
        /// </summary>
        public ContactListOutcome ListContacts(string? filter = null, string? folderId = null, string? storeId = null, int offset = 0)
        {
            if (offset < 0)
            {
                throw new ArgumentException("offset is 0, or the nextOffset of the answer before.", nameof(offset));
            }

            if (!string.IsNullOrWhiteSpace(filter) && !filter!.Any(char.IsLetterOrDigit))
            {
                throw new ArgumentException(
                    "filter holds no letter and no digit, so there is nothing to look for. Leave it out to list every contact.", nameof(filter));
            }

            (string?, string?, string?) asked = (filter, folderId, storeId);
            ContactList? kept = _contactList;
            ContactList list = offset > 0 && kept != null && kept.Asked == asked && MonotonicClock.UtcNow - kept.ReadUtc <= ContactListKept
                ? kept
                : ReadContactList(asked);

            // With very many folders their lines alone would fill the answer, and every page after it.
            int lines = list.Folders.Sum(f => CharsOf(f.Folder));
            bool everyFolder = lines <= ContactAnswerChars / 2;
            List<ContactFolderView> folders = new List<ContactFolderView>();
            int chars = everyFolder ? lines : 0;
            int place = 0;
            int? nextOffset = null;
            foreach ((ComContactFolder folder, IReadOnlyList<ComContactRow> rows) in list.Folders)
            {
                List<ContactRowView> onPage = new List<ContactRowView>();
                foreach (ComContactRow row in rows)
                {
                    int at = place++;
                    if (at < offset || nextOffset != null)
                    {
                        continue;
                    }

                    chars += row.Values.Sum(v => v.Key.Length + CharsInAnswer(v.Value) + 6) + 70 + (everyFolder || onPage.Count > 0 ? 0 : CharsOf(folder));
                    if (chars > ContactAnswerChars && at > offset)
                    {
                        nextOffset = at;
                        continue;
                    }

                    onPage.Add(ToContactRowView(row, folder));
                }

                if (everyFolder || onPage.Count > 0)
                {
                    folders.Add(new ContactFolderView
                    {
                        FolderId = OutlookIds.FolderIdFromEntryId(folder.EntryId),
                        Folder = folder.Path,
                        Store = folder.StoreDisplayName,
                        StoreId = StoreIdForEntries(folder.StoreEntryId, folder.EntryId),
                        Shared = folder.Shared ? true : (bool?)null,
                        Matched = rows.Count,
                        Contacts = onPage,
                    });
                }
            }

            _contactList = nextOffset == null ? null : list;
            int notNamed = list.Folders.Count - folders.Count;
            List<string> advice = new List<string>();
            if (list.NotRead.Count > 0)
            {
                advice.Add(ContactsNotReadAdvice);
            }

            if (notNamed > 0)
            {
                advice.Add("There are too many contacts folders to name them all: those without a contact in this answer are only counted, in "
                    + "foldersNotNamed. store_id gives those of one mailbox.");
            }

            return new ContactListOutcome
            {
                Matched = place,
                Offset = offset > 0 ? offset : (int?)null,
                NextOffset = nextOffset,
                Folders = folders,
                FoldersNotNamed = notNamed == 0 ? (int?)null : notNamed,
                NotRead = NotReadView.Of(list.NotRead),
                Advice = advice.Count == 0 ? null : string.Join(" ", advice),
            };
        }

        private ContactList ReadContactList((string? Filter, string? FolderId, string? StoreId) asked)
        {
            DateTime now = MonotonicClock.UtcNow;
            ComContactFolders listed = ContactFoldersOf(asked.FolderId, asked.StoreId);
            List<ComNotRead> notRead = listed.NotRead.ToList();
            ContactFilter fits = ContactFilter.Of(asked.Filter);
            return new ContactList(asked, now, listed.Folders.Select(folder => (folder, ReadContactRows(folder, fits, notRead))).ToList(), notRead);
        }

        private ContactRowView ToContactRowView(ComContactRow row, ComContactFolder folder)
        {
            List<string> cutOff = row.Values.Where(v => v.Value.Length >= OutlookComSession.TableTextLimit).Select(v => v.Key).ToList();
            return new ContactRowView
            {
                Id = ContactIdOf(row.EntryId, folder.StoreEntryId),
                Mark = MarkOf(row.ModifiedUtc),
                Group = row.IsGroup ? true : (bool?)null,
                Fields = ContactFieldsForAnswer(row.Values),
                CutOff = cutOff.Count == 0 ? null : cutOff,
            };
        }

        /// <summary>
        /// The contacts of these ids, whole. One that does not open has its error in its place. An answer that is full names
        /// the ids that are left; one contact always fits.
        /// </summary>
        public ContactReadOutcome ReadContacts(IReadOnlyList<string>? ids)
        {
            if (ids == null || ids.Count == 0)
            {
                throw new ArgumentException("ids is required: the ids list_contacts gave.", nameof(ids));
            }

            List<string> asked = ids.Distinct(StringComparer.Ordinal).ToList();
            List<ContactView> contacts = new List<ContactView>();
            int chars = 0;
            foreach (string id in asked)
            {
                ContactView view;
                try
                {
                    (ComContact? contact, string? problem) = OpenContact(id);
                    view = contact == null ? new ContactView { Id = id, Error = problem } : ToContactView(id, contact);
                }
                catch (TimeoutException) when (contacts.Count > 0)
                {
                    // Outlook stopped answering. What was read is not thrown away, and the next call says what is wrong.
                    break;
                }

                chars += CharsOf(view);
                if (chars > ContactAnswerChars && contacts.Count > 0)
                {
                    break;
                }

                contacts.Add(view);
            }

            return new ContactReadOutcome
            {
                Contacts = contacts,
                Next = contacts.Count == asked.Count ? null : asked.Skip(contacts.Count).ToList(),
            };
        }

        /// <summary>The folders a list is about; a folder asked for by its ID may be one Outlook hides.</summary>
        private ComContactFolders ContactFoldersOf(string? folderId, string? storeId)
        {
            if (folderId != null)
            {
                CheckFolderInRequestedStore(
                    storeId, OutlookIds.ProviderUidHexOf(DecodeFolderIdOrThrow(folderId, "folder_id")), folderId);
                return new ComContactFolders(new[] { OpenContactFolder(folderId) }, Array.Empty<ComNotRead>());
            }

            string? storeEntryId = storeId == null ? null : ResolveStoreId(storeId, "store_id").StoreId;
            return _gateway.Run(s =>
            {
                // The storeIds in the answer are then the ones list_accounts shows.
                GetStoreDetails(s);
                return s.ListContactFolders(storeEntryId);
            });
        }

        /// <summary>The contacts folder an ID names; <see cref="ArgumentException"/> when it is none.</summary>
        private ComContactFolder OpenContactFolder(string folderId)
        {
            string entryId = DecodeFolderIdOrThrow(folderId, "folder_id");
            (ComContactFolder? folder, string? error) = _gateway.Run(s =>
            {
                ComContactFolder? f = s.TryDescribeContactFolder(entryId, out string? e);
                return (f, e);
            });
            if (folder != null)
            {
                return folder;
            }

            throw new ArgumentException(
                error == ContactErrorTokens.NotAContactsFolder
                    ? "The folder with ID '" + folderId + "' (folder_id) is not a contacts folder. list_contacts gives those there are."
                    : DescribeFolderNotOpened("folder_id", folderId, error, LastKnownStoreListing()),
                "folder_id");
        }

        /// <summary>
        /// The contacts of a folder that fit, by name. One that fails is put in <paramref name="notRead"/> with what was read of
        /// it, so that the others are still listed.
        /// </summary>
        private IReadOnlyList<ComContactRow> ReadContactRows(ComContactFolder folder, ContactFilter fits, List<ComNotRead> notRead)
        {
            // By entry id: a contact that is added while the pages are read shifts the rows, and one can come twice.
            Dictionary<string, ComContactRow> rows = new Dictionary<string, ComContactRow>(StringComparer.OrdinalIgnoreCase);
            try
            {
                int? skip = 0;
                while (skip.HasValue)
                {
                    ComContactRows page = _gateway.Run(s => s.ReadContactRows(folder.EntryId, folder.StoreEntryId, skip.Value));
                    foreach (ComContactRow row in page.Rows.Where(fits.Fits))
                    {
                        rows[row.EntryId] = row;
                    }

                    skip = page.NextSkipRows;
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not OutlookUnavailableException)
            {
                notRead.Add(new ComNotRead(folder.StoreDisplayName, folder.Path, WhyFailed(ex)));
            }

            return rows.Values
                .OrderBy(r => ContactNameOf(r.Values), StringComparer.OrdinalIgnoreCase)
                .ThenBy(r => r.EntryId, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>The contact an id names, or why there is none to read.</summary>
        private (ComContact? Contact, string? Problem) OpenContact(string? id)
        {
            string entryId;
            string? storeId;
            try
            {
                (entryId, storeId, _, _, _) = ResolveToEntryId(id ?? string.Empty);
            }
            catch (ArgumentException)
            {
                return (null, "There is no contact with the id '" + id + "' in this session: list_contacts gives the ids.");
            }
            catch (InvalidOperationException ex)
            {
                return (null, ex.Message);
            }

            try
            {
                (ComContact? contact, string? error) = ReadContactOf(entryId, storeId);
                if (contact != null)
                {
                    return (contact, null);
                }

                switch (error)
                {
                    case ContactErrorTokens.ItemNotFound:
                        return (null, "There is no contact with this id any more: it was moved or deleted for good. list_contacts gives "
                            + "the contacts there are." + DescribeUnopenedForNotFound(LastKnownStoreListing(), "contact"));
                    case ContactErrorTokens.NotAContact:
                        return (null, "This is not a contact: read shows it.");
                    default:
                        return (null, "Outlook could not read it (" + (error ?? "unknown") + ").");
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException
                && ex is not TimeoutException && ex is not OutlookUnavailableException)
            {
                return (null, "Outlook could not read it (" + WhyFailed(ex) + ").");
            }
        }

        /// <summary>One contact by its entry id, looked for in every mailbox when none is given.</summary>
        private (ComContact? Contact, string? Error) ReadContactOf(string entryId, string? storeId)
        {
            return _gateway.Run(s =>
            {
                ComContact? contact = s.TryReadContact(entryId, storeId, out string? error);
                if (ShouldSearchOtherStores(storeId, contact != null, error))
                {
                    foreach (ComStoreDetail store in GetStoreDetails(s))
                    {
                        contact = s.TryReadContact(entryId, store.StoreId, out error);
                        if (!KeepSearchingStores(contact != null, error))
                        {
                            break;
                        }
                    }
                }

                return (contact, error);
            });
        }

        private ContactView ToContactView(string id, ComContact contact)
        {
            return new ContactView
            {
                Id = id,
                Mark = MarkOf(contact.ModifiedUtc),
                Group = contact.IsGroup ? true : (bool?)null,
                FolderId = OutlookIds.FolderIdFromEntryId(contact.Folder?.EntryId),
                Folder = contact.Folder?.Path,
                Store = contact.Folder?.StoreDisplayName,
                StoreId = StoreIdForEntries(contact.Folder?.StoreEntryId, contact.Folder?.EntryId ?? contact.EntryId),
                Shared = contact.Folder?.Shared == true ? true : (bool?)null,
                Fields = ContactFieldsForAnswer(contact.Values),
                NotesHaveFormatting = contact.FormattedNotes != null ? true : (bool?)null,
                OwnFields = contact.OwnFields?.Count > 0 ? contact.OwnFields : null,
                Attachments = contact.Attachments.Count == 0
                    ? null
                    : contact.Attachments.Select(a => new ContactAttachmentView
                    {
                        Index = a.Index,
                        Name = a.FileName,
                        Size = a.SizeBytes,
                        Photo = a.Index == contact.PhotoIndex ? true : (bool?)null,
                    }).ToList(),
                NotRead = contact.Unread.Count == 0 ? null : contact.Unread,
            };
        }

        /// <summary>
        /// The short id of a contact: the same one each time it is met, and also after it was moved
        /// (<see cref="RelocateContact"/>), so that an assistant can go on with the ids it has.
        /// </summary>
        private string ContactIdOf(string entryId, string? storeEntryId)
        {
            return _contactIds.GetOrAdd(entryId, _ =>
            {
                string id = NextHitId();
                _hits[id] = new CachedHit { LocatedEntryId = entryId, LocatedStoreId = storeEntryId, LocatedVia = "contact" };
                return id;
            });
        }

        /// <summary>Lets every id of a contact that got another entry id lead to it.</summary>
        private void RelocateContact(string oldEntryId, ComContact now)
        {
            if (string.Equals(oldEntryId, now.EntryId, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            foreach (CachedHit hit in _hits.Values.Where(h => string.Equals(h.LocatedEntryId, oldEntryId, StringComparison.OrdinalIgnoreCase)))
            {
                hit.LocatedEntryId = now.EntryId;
                hit.LocatedStoreId = now.Folder?.StoreEntryId;
            }

            if (_contactIds.TryRemove(oldEntryId, out string? id))
            {
                _contactIds[now.EntryId] = id;
            }
        }

        /// <summary>What a change gives back to show that the contact was not changed since it was read.</summary>
        private static string MarkOf(DateTime? modifiedUtc)
        {
            return modifiedUtc?.ToString("yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", CultureInfo.InvariantCulture) ?? "unknown";
        }

        private static IReadOnlyDictionary<string, object> ContactFieldsForAnswer(IReadOnlyDictionary<string, string> values)
        {
            return ContactFields.All.Where(f => values.ContainsKey(f.Name)).ToDictionary(f => f.Name, f => ContactValues.ForAnswer(f, values[f.Name]));
        }

        /// <summary>What a person calls a contact with these values; empty when it has no name at all.</summary>
        private static string ContactNameOf(IReadOnlyDictionary<string, string> values)
        {
            return new[] { "FullName", ContactFields.GroupName, "CompanyName", "FileAs", "Email1Address" }
                .Select(name => values.TryGetValue(name, out string? value) ? value : string.Empty)
                .FirstOrDefault(value => value.Length > 0) ?? string.Empty;
        }

        /// <summary>Why a call failed, for an answer: never the text of an Outlook failure, which says nothing to anybody.</summary>
        private static string WhyFailed(Exception ex)
        {
            return OutlookComSession.IsComCallFailure(ex) ? OutlookComSession.DescribeComFailure(ex) : ex.Message;
        }

        /// <summary>About how much of an answer the line of a folder takes, without its contacts.</summary>
        private static int CharsOf(ComContactFolder folder) => CharsInAnswer(folder.Path) + 400;

        private static int CharsOf(ContactView view)
        {
            return 500
                + CharsInAnswer(view.Error) + CharsInAnswer(view.Folder) + CharsInAnswer(view.Store)
                + (view.Fields ?? new Dictionary<string, object>()).Sum(f => f.Key.Length + 6 + CharsOfValue(f.Value))
                + (view.OwnFields ?? new Dictionary<string, string>()).Sum(f => CharsInAnswer(f.Key) + CharsInAnswer(f.Value) + 6)
                + (view.Attachments ?? Array.Empty<ContactAttachmentView>()).Sum(a => CharsInAnswer(a.Name) + 50);
        }

        /// <summary>The same for a field's value: a text, a list or yes.</summary>
        private static int CharsOfValue(object? value)
        {
            return value is string[] items ? items.Sum(item => CharsInAnswer(item) + 3) : CharsInAnswer(value?.ToString());
        }

        /// <summary>
        /// About how much of an answer a text takes: a character for a character, and the two to four bytes of one outside plain
        /// English, which is more of a token than a plain letter is.
        /// </summary>
        private static int CharsInAnswer(string? text)
        {
            return text == null ? 0 : Encoding.UTF8.GetByteCount(text) + text.Count(c => c < ' ' || c == '"' || c == '\\');
        }

        /// <summary>What one list of contacts found: every folder, with those of its contacts that fit.</summary>
        private sealed class ContactList
        {
            public ContactList(
                (string? Filter, string? FolderId, string? StoreId) asked,
                DateTime readUtc,
                IReadOnlyList<(ComContactFolder Folder, IReadOnlyList<ComContactRow> Rows)> folders,
                IReadOnlyList<ComNotRead> notRead)
            {
                Asked = asked;
                ReadUtc = readUtc;
                Folders = folders;
                NotRead = notRead;
            }

            public (string? Filter, string? FolderId, string? StoreId) Asked { get; }

            /// <summary>When reading it began, by the <see cref="MonotonicClock"/>.</summary>
            public DateTime ReadUtc { get; }

            public IReadOnlyList<(ComContactFolder Folder, IReadOnlyList<ComContactRow> Rows)> Folders { get; }

            public IReadOnlyList<ComNotRead> NotRead { get; }
        }
    }
}
