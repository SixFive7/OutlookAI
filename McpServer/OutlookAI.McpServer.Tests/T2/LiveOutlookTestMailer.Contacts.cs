// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for contacts and calendars: their lists for the count of every store, the sweep of tagged
/// contacts, contact groups and appointments (a contact's birthday is one), and the look into every other store. All of
/// it reads tables; an item is opened only to delete it.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>olFolderCalendar, swept where a test may write contacts (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>).</summary>
    internal const int CalendarFolderId = CorpusItemKinds.CalendarFolderId;

    /// <summary>olFolderContacts, swept where a test may write contacts.</summary>
    internal const int ContactsFolderId = CorpusItemKinds.ContactsFolderId;

    /// <summary>olFolderDeletedItems.</summary>
    private const int DeletedItemsFolderId = 3;

    /// <summary>PR_STORE_RECORD_KEY: the mailbox or data file a store entry is.</summary>
    private const string StoreRecordKeyTag = "http://schemas.microsoft.com/mapi/proptag/0x0FFA0102";

    private const string ContainerClassTag = "http://schemas.microsoft.com/mapi/proptag/0x3613001F";

    private const string HiddenFolderTag = "http://schemas.microsoft.com/mapi/proptag/0x10F4000B";

    /// <summary>
    /// The columns that the tag is looked for in: EntryID, subject, message class, full name, company and notes. By
    /// their MAPI numbers, which a folder of mail has too, and else by Outlook's names. A table cuts a text off at 255
    /// characters.
    /// </summary>
    private static readonly IReadOnlyList<string>[] TagColumns =
    {
        CensusTableRow.IdColumnNames,
        CensusTableRow.SubjectColumnNames,
        new[] { "MessageClass", "http://schemas.microsoft.com/mapi/proptag/0x001A001F" },
        new[] { "http://schemas.microsoft.com/mapi/proptag/0x3001001F", "FullName" },
        new[] { "http://schemas.microsoft.com/mapi/proptag/0x3A16001F", "CompanyName" },
        new[] { "http://schemas.microsoft.com/mapi/proptag/0x1000001F", "Body" },
    };

    // ------------------------------------------------------------------ the text that carries the tag

    /// <summary>
    /// The texts of an item in which the tag is looked for, the subject first. Outlook makes a contact's subject from
    /// its name, so a contact or a contact group can carry the tag in its full name, its company or the first line of
    /// its notes instead. Mail and appointments carry it in the subject alone.
    /// </summary>
    internal static IEnumerable<string?> TagTexts(
        string? messageClass, string? subject, Func<string?> fullName, Func<string?> company, Func<string?> notes)
    {
        yield return subject;
        if (IsContactOrGroup(messageClass))
        {
            yield return fullName();
            yield return company();
            yield return FirstLine(notes());
        }
    }

    private static bool IsContactOrGroup(string? messageClass)
    {
        return messageClass != null
            && (messageClass.StartsWith("IPM.Contact", StringComparison.OrdinalIgnoreCase)
                || messageClass.StartsWith("IPM.DistList", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Whether a message class is one <see cref="StoreWriteKind.Contact"/> is for: a contact, a contact group or an appointment.</summary>
    internal static bool IsContactOrAppointment(string? messageClass)
    {
        return IsContactOrGroup(messageClass)
            || (messageClass != null && messageClass.StartsWith("IPM.Appointment", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>A text up to its first line break.</summary>
    internal static string? FirstLine(string? text)
    {
        int end = text == null ? -1 : text.AsSpan().IndexOfAny('\r', '\n');
        return end < 0 ? text : text![..end];
    }

    /// <summary>The texts of an opened item, each read only when it is asked for.</summary>
    private static IEnumerable<string?> TagTextsOf(object item)
    {
        dynamic opened = item;
        return TagTexts(
            TryRead<string>(() => (string?)opened.MessageClass),
            TryRead<string>(() => (string?)opened.Subject),
            () => TryRead<string>(() => (string?)opened.FullName) ?? TryRead<string>(() => (string?)opened.DLName),
            () => TryRead<string>(() => (string?)opened.CompanyName),
            () => TryRead<string>(() => (string?)opened.Body));
    }

    /// <summary>The text of an opened item that carries the tag, or its subject when none does. A delete goes by
    /// this.</summary>
    private static string? TagCarrier(object item)
    {
        string? subject = null;
        bool first = true;
        foreach (string? text in TagTextsOf(item))
        {
            if (CarriesSubjectTag(text))
            {
                return text;
            }

            subject = first ? text : subject;
            first = false;
        }

        return subject;
    }

    // ------------------------------------------------------------------ the count guard

    /// <summary>
    /// What a folder holds, or null when it is neither mail, contacts nor appointments. A folder that does not say
    /// fails the count: when it is passed over, a change in its contacts would not be seen.
    /// </summary>
    private static CensusFolderKind? KindOfFolder(dynamic folder)
    {
        return (int)folder.DefaultItemType switch
        {
            0 => CensusFolderKind.Mail,
            1 => CensusFolderKind.Calendar,
            2 => CensusFolderKind.Contacts,
            _ => null,
        };
    }

    /// <summary>
    /// Whether a contacts folder is one that Exchange keeps for itself, such as the addresses lately written to or the
    /// company's own list. These change by themselves, so a change there is noted and fails nothing.
    /// </summary>
    private static bool IsExchangesOwnContactsFolder(dynamic folder)
    {
        return ReadProperty(folder, HiddenFolderTag) is true
            || (ReadProperty(folder, ContainerClassTag) is string held
                && !string.Equals(held, "IPF.Contact", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// One contacts folder or calendar for the count of every store: each item by its EntryID, a contact with its last
    /// change and size. A list that did not read is read once more; when that fails too the whole reading fails,
    /// because nothing shows then that the folder was left alone. Where a change fails nothing, in the test mailbox and
    /// in a folder that changes by itself, the items are only counted.
    /// </summary>
    internal static FolderCensus CaptureContactsOrCalendar(
        dynamic folder, string key, bool isVolatile, CensusFolderKind kind, CensusIdentityPlan plan)
    {
        plan.NoteFolderMeasured();
        if (isVolatile || plan.CountsOnly)
        {
            return FolderCensus.CountOnly(
                CountItems(folder), isVolatile ? CensusCountReason.SelfPruningFolder : CensusCountReason.PlanIsCountOnly, kind);
        }

        for (bool secondRead = false; ; secondRead = true)
        {
            try
            {
                List<CensusItem> listed = ListContactsOrCalendar(folder, kind);
                plan.NoteListed(listed.Count);
                return FolderCensus.WithItems(listed, kind);
            }
            catch (Exception ex) when (IsReadingFailure(ex))
            {
                if (secondRead)
                {
                    throw new InvalidOperationException(
                        "'" + key + "' could not be listed in two tries (" + ex.GetType().Name + ": " + ex.Message + "), so nothing in it is proven untouched.", ex);
                }
            }
        }
    }

    private static List<CensusItem> ListContactsOrCalendar(dynamic folder, CensusFolderKind kind)
    {
        List<object?[]> rows = ReadRows(
            folder, CensusTableRow.IdColumnNames, CensusTableRow.SubjectColumnNames, new[] { LastModificationTimeUtcColumn }, CensusTableRow.SizeColumnNames);
        int held = CountItems(folder);
        if (held != rows.Count)
        {
            throw new InvalidDataException("its table gave " + rows.Count.ToString(CultureInfo.InvariantCulture) + " rows and it holds "
                + held.ToString(CultureInfo.InvariantCulture) + " items");
        }

        List<CensusItem> listed = new(rows.Count);
        HashSet<string> seen = new(StringComparer.Ordinal);
        foreach (object?[] row in rows)
        {
            CensusItem? item = CensusTableRow.ProjectContactOrAppointment(row, withState: kind == CensusFolderKind.Contacts);
            if (item == null || !seen.Add(item.Value.Id))
            {
                throw new InvalidDataException("a row of its table names no item, or one named already");
            }

            listed.Add(item.Value);
        }

        return listed;
    }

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

    // ------------------------------------------------------------------ the sweep

    /// <summary>
    /// The folders that a sweep of one store takes: those asked for, or the usual set. Contacts and the Calendar are
    /// swept only where a test may write contacts (<see cref="StoreWriteAllowlist.HoldsTestContacts"/>); anywhere else
    /// nothing in them is deleted.
    /// </summary>
    internal static IReadOnlyList<int> FoldersToSweep(int[]? asked, bool withContacts)
    {
        return (asked ?? SweepFolderIds).Where(id => withContacts || (id != ContactsFolderId && id != CalendarFolderId)).ToList();
    }

    /// <summary>
    /// The contacts, contact groups and appointments in one of a store's folders that carry <paramref name="wanted"/>, each by
    /// the text that carries it. Of Contacts and the Calendar every folder beneath counts too; in Deleted Items only the
    /// contacts that a look by subject misses. A folder that is there and does not read throws, and never counts as empty.
    /// </summary>
    internal static IReadOnlyList<string> TaggedContacts(object session, object store, int folderId, string wanted)
    {
        List<string> texts = new();
        OnTaggedContacts(session, store, folderId, wanted, (_, _, tagged) => texts.AddRange(tagged.Select(t => t.Text)));
        return texts;
    }

    /// <summary>
    /// Deletes what <see cref="TaggedContacts"/> finds. Each item is opened by its EntryID and looked at again:
    /// one of its texts must carry the tag and <paramref name="uniqueMarker"/>. An item in a folder beneath is moved to
    /// the main folder first and deleted there, so that a test folder can be removed afterwards (see
    /// <see cref="DeleteTestFolders"/>).
    /// </summary>
    internal static int DeleteTaggedContacts(object session, object store, int folderId, string uniqueMarker)
    {
        string storeId = (string)((dynamic)store).StoreID;
        int deleted = 0;
        OnTaggedContacts(session, store, folderId, uniqueMarker, (main, isMain, tagged) =>
        {
            foreach ((string id, _) in tagged)
            {
                dynamic? item = null;
                object? moved = null;
                try
                {
                    item = ((dynamic)session).GetItemFromID(id, storeId);
                    IEnumerable<string?> texts = TagTextsOf((object)item);
                    if (!texts.Any(t => CarriesSubjectTag(t) && t.Contains(uniqueMarker, StringComparison.Ordinal)))
                    {
                        continue;
                    }

                    if (isMain)
                    {
                        item.Delete();
                        deleted++;
                    }
                    else
                    {
                        moved = item.Move((dynamic)main);
                    }
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    // It stays where it is, and the count after every sweep still finds it.
                }
                finally
                {
                    Release(moved);
                    Release(item);
                }
            }
        });
        return deleted;
    }

    /// <summary>
    /// The folder a test folder's items are deleted from: Contacts for a contacts folder, the Calendar for a calendar,
    /// the Inbox for everything else.
    /// </summary>
    private static object PermanentFolderFor(object store, object folder)
    {
        int folderId = TryRead<int?>(() => (int?)((dynamic)folder).DefaultItemType) switch
        {
            1 => CalendarFolderId,
            2 => ContactsFolderId,
            _ => SpecialFolders.OlFolderInbox,
        };
        object? session = null;
        try
        {
            session = ((dynamic)store).Session;
            return folderId != SpecialFolders.OlFolderInbox
                && ResolveWithoutCreating(session!, store, folderId, out object? permanent, out _) == OutlookComSession.DefaultFolderResolution.Resolved
                ? permanent!
                : (object)((dynamic)store).GetDefaultFolder(SpecialFolders.OlFolderInbox);
        }
        finally
        {
            Release(session);
        }
    }

    /// <summary>
    /// Gives <paramref name="found"/> the main folder, whether the folder looked in is that one, and the tagged items in
    /// it. The folders beneath come before the main one.
    /// </summary>
    private static void OnTaggedContacts(
        object session, object store, int folderId, string wanted, Action<object, bool, IReadOnlyList<(string Id, string Text)>> found)
    {
        object? main = null;
        try
        {
            switch (ResolveWithoutCreating(session, store, folderId, out main, out _))
            {
                case OutlookComSession.DefaultFolderResolution.Absent:
                    return;
                case OutlookComSession.DefaultFolderResolution.Unreadable:
                    throw new InvalidOperationException(DescribeUnprovenFolder(folderId));
                default:
                    break;
            }

            if (folderId == DeletedItemsFolderId)
            {
                found(main!, true, FindTagged(main!, wanted, onlyWhereTheSubjectLacksIt: true));
                return;
            }

            VisitFolders(main!, 0, (folder, depth) => found(main!, depth == 0, FindTagged(folder, wanted)));
        }
        catch (Exception ex) when (IsReadingFailure(ex))
        {
            throw new InvalidOperationException(
                "Default folder " + folderId.ToString(CultureInfo.InvariantCulture) + " or one beneath it did not read ("
                + ex.GetType().Name + ": " + ex.Message + "), so it is not proven free of tagged contacts and appointments.", ex);
        }
        finally
        {
            Release(main);
        }
    }

    /// <summary>The items of one folder that carry <paramref name="wanted"/>, compared exactly on every row: each one's
    /// EntryID and the text that carries it.</summary>
    private static IReadOnlyList<(string Id, string Text)> FindTagged(object folder, string wanted, bool onlyWhereTheSubjectLacksIt = false)
    {
        List<(string Id, string Text)> found = new();
        foreach (object?[] row in ReadRows(folder, TagColumns))
        {
            string? subject = row[1] as string;
            IEnumerable<string?> texts = TagTexts(row[2] as string, subject, () => row[3] as string, () => row[4] as string, () => row[5] as string);
            string? carrier = texts.FirstOrDefault(t => t != null && t.Contains(wanted, StringComparison.Ordinal));
            if (carrier == null
                || (onlyWhereTheSubjectLacksIt && subject != null && subject.Contains(wanted, StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            found.Add((row[0] as string ?? throw new InvalidDataException("a tagged row of the table has no EntryID"), carrier));
        }

        return found;
    }

    /// <summary>Visits every folder beneath <paramref name="folder"/>, then the folder itself, with its depth.</summary>
    private static void VisitFolders(object folder, int depth, Action<object, int> visit)
    {
        if (depth > 32)
        {
            throw new InvalidDataException("the folders go deeper than 32");
        }

        dynamic? children = null;
        try
        {
            children = ((dynamic)folder).Folders;
            int count = (int)children.Count;
            for (int i = 1; i <= count; i++)
            {
                object? child = null;
                try
                {
                    child = children[i];
                    VisitFolders(child!, depth + 1, visit);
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

        visit(folder, depth);
    }

    // ------------------------------------------------------------------ every other store

    /// <summary>
    /// Read-only: how many tagged contacts, contact groups and appointments stand in the contacts folders and calendars
    /// of every store of the profile but the test mailbox. Outlook can put a contact's birthday in the calendar of
    /// another store than the contact's own. The test mailbox under another entry and public folders are passed over,
    /// and the answer says so. Counts only.
    /// </summary>
    public static IReadOnlyList<ContactsElsewhere> ReadContactsOutsideTheHub(string hubStoreDisplayName)
    {
        return RunSta<IReadOnlyList<ContactsElsewhere>>(
            () =>
            {
                dynamic app = CreateOutlookApplication();
                dynamic? ns = null;
                dynamic? stores = null;
                dynamic? hub = null;
                try
                {
                    ns = app.GetNamespace("MAPI");
                    stores = ns.Stores;
                    hub = FindStore(stores, hubStoreDisplayName)
                        ?? throw new InvalidOperationException("Store not found for the look outside the hub.");
                    string? hubKey = ReadHexProperty(hub, StoreRecordKeyTag);
                    List<ContactsElsewhere> readings = new();
                    foreach (StoreSlot slot in StoreWalker.Walk((object)stores))
                    {
                        if (!slot.Opened)
                        {
                            readings.Add(new ContactsElsewhere(
                                "store " + slot.Position.ToString(CultureInfo.InvariantCulture) + " of the profile", 0, "it did not open: " + slot.OpenFailure));
                            continue;
                        }

                        ContactsElsewhere? reading = ReadContactsOf(slot.Store!, hubStoreDisplayName, hubKey);
                        if (reading != null)
                        {
                            readings.Add(reading);
                        }
                    }

                    return readings;
                }
                finally
                {
                    Release(hub);
                    Release(stores);
                    Release(ns);
                    Release(app);
                }
            },
            CensusStaBudget);
    }

    /// <summary>One store for <see cref="ReadContactsOutsideTheHub"/>; null for the test mailbox itself.</summary>
    internal static ContactsElsewhere? ReadContactsOf(object store, string hubStoreDisplayName, string? hubRecordKey)
    {
        dynamic opened = store;
        string? name = TryRead<string>(() => (string?)opened.DisplayName);
        if (string.Equals(name, hubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        name ??= "a store without a name";
        if (hubRecordKey != null && string.Equals(ReadHexProperty(opened, StoreRecordKeyTag), hubRecordKey, StringComparison.Ordinal))
        {
            return new ContactsElsewhere(name, 0, null, "the hub's own mailbox under another entry");
        }

        if (TryRead<int?>(() => (int?)opened.ExchangeStoreType) == StoreTypes.PublicFolders)
        {
            return new ContactsElsewhere(name, 0, null, "public folders");
        }

        object? root = null;
        int tagged = 0;
        try
        {
            root = opened.GetRootFolder();
            VisitFolders(root!, 0, (folder, depth) =>
            {
                CensusFolderKind? kind = depth == 0 ? null : KindOfFolder(folder);
                if (kind == CensusFolderKind.Calendar || (kind == CensusFolderKind.Contacts && !IsExchangesOwnContactsFolder(folder)))
                {
                    tagged += FindTagged(folder, SubjectTag).Count;
                }
            });
            return new ContactsElsewhere(name, tagged);
        }
        catch (Exception ex) when (IsReadingFailure(ex))
        {
            return new ContactsElsewhere(name, tagged, "a contacts folder or calendar did not read: " + ex.GetType().Name + ": " + ex.Message);
        }
        finally
        {
            Release(root);
        }
    }

    // ------------------------------------------------------------------ reading a folder

    /// <summary>
    /// Every row of a folder's table with the columns asked for, in that order; each column is given in the spellings
    /// it can have. Throws when a column is not taken or a block has another shape, so that a folder that could not be
    /// read never looks empty.
    /// </summary>
    private static List<object?[]> ReadRows(object folder, params IReadOnlyList<string>[] wanted)
    {
        dynamic? table = null;
        dynamic? before = null;
        dynamic? columns = null;
        try
        {
            table = ((dynamic)folder).GetTable();
            before = table.Columns;
            before.RemoveAll();
            foreach (IReadOnlyList<string> spellings in wanted)
            {
                AddCensusColumn(table, spellings);
            }

            columns = table.Columns;
            if ((int)columns.Count != wanted.Length)
            {
                throw new InvalidDataException("the table did not take every column asked for");
            }

            List<object?[]> rows = new();
            while (!(bool)table.EndOfTable)
            {
                object? block = table.GetArray(CensusTableRowBatch);
                if (block is not Array { Rank: 2 } values || values.GetLength(0) == 0 || values.GetLength(1) != wanted.Length)
                {
                    throw new InvalidDataException("the table gave a block of another shape than it was asked for");
                }

                rows.AddRange(CensusTableRow.Rows(values));
            }

            return rows;
        }
        finally
        {
            Release(columns);
            Release(before);
            Release(table);
        }
    }

    /// <summary>A folder that did not read: a failed call, or an answer of a shape nobody can use.</summary>
    private static bool IsReadingFailure(Exception ex) => ex is InvalidDataException || OutlookComSession.IsComCallFailure(ex);
}

/// <summary>What <see cref="LiveOutlookTestMailer.ReadContactsOutsideTheHub"/> found in one store. Counts only.</summary>
/// <param name="Store">The store's display name.</param>
/// <param name="Tagged">Its tagged contacts, contact groups and appointments.</param>
/// <param name="NotRead">Why the count is not whole, or null.</param>
/// <param name="PassedOver">Why the store was not looked in, or null.</param>
public sealed record ContactsElsewhere(string Store, int Tagged, string? NotRead = null, string? PassedOver = null);
