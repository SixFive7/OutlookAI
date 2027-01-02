// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's sweep: it counts and deletes what carries the tag and the run's marker in the folders where a test's
/// mail can end up, looks through a whole store for what is tagged, and says where an item is.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// Deletes every item in the store's swept folders (<see cref="SweepFolderIds"/>, or <paramref name="folderIds"/>)
    /// whose subject contains both the tag and <paramref name="uniqueMarker"/>, so only what this run made. Delete()
    /// moves an item to Deleted Items, and that folder comes last, so there it is deleted for good. Returns how many
    /// were deleted.
    /// </summary>
    public static int DeleteTaggedArtifacts(string storeDisplayName, string uniqueMarker, int[]? folderIds = null)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(DeleteTaggedArtifacts));
        RequireStrongMarker(uniqueMarker);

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
            "Tagged artifacts kept (re)appearing for the whole cleanup window - manual check required.");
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

        RequireStrongMarker(uniqueMarker);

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
                catch (COMException ex) when (ComCorpusMailbox.SaysItIsGone(ex))
                {
                    return false; // already gone
                }

                string? subject = TagCarrier((object)item);
                RequireTagged(subject, uniqueMarker, "delete the item");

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
    /// Counts the items in the store's swept folders (<see cref="SweepFolderIds"/>, or <paramref name="folderIds"/>)
    /// whose subject contains <paramref name="subjectFragment"/>. This is the count that proves a run left nothing
    /// behind. Read-only, and it gives a number only. It throws when a folder cannot be counted.
    /// </summary>
    public static int CountTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        return TextsOfTaggedArtifacts(storeDisplayName, subjectFragment, folderIds).Count;
    }

    /// <summary>
    /// The items of that count, each by its subject, or for a contact by the text that carries
    /// <paramref name="subjectFragment"/>; null where the subject did not read. To be compared and never printed: one can be
    /// a person's.
    /// </summary>
    internal static IReadOnlyList<string?> TextsOfTaggedArtifacts(string storeDisplayName, string subjectFragment, int[]? folderIds = null)
    {
        RequireTagFragment(subjectFragment, "sweep");
        bool withContacts = LiveStoreWriteGuard.Allowlist.HoldsTestContacts(storeDisplayName);
        IReadOnlyList<int> folders = FoldersToSweep(folderIds, withContacts);
        return WithStore<IReadOnlyList<string?>>(storeDisplayName, "the artifact sweep", (ns, store) =>
        {
            List<string?> texts = new();
            foreach (int folderId in folders)
            {
                if (folderId != ContactsFolderId && folderId != CalendarFolderId)
                {
                    texts.AddRange((IReadOnlyList<string?>)MatchingInFolder((object)ns, store, folderId, subjectFragment));
                }

                if (withContacts && folderId is ContactsFolderId or CalendarFolderId or DeletedItemsFolderId)
                {
                    texts.AddRange(TaggedContacts((object)ns, (object)store, folderId, subjectFragment));
                }
            }

            return texts;
        });
    }

    /// <summary>
    /// The subjects of the items in one default folder that carry <paramref name="subjectFragment"/>. It reads a table with a
    /// DASL LIKE filter, or <c>Items.Restrict</c> where there is no table. The folder is looked up without making it
    /// (<see cref="ResolveWithoutCreating"/>). A folder the store does not have holds none. One that could not be looked
    /// in throws: taken for empty, it would prove a clean mailbox that nobody saw. An Exchange store is asked once more
    /// for such a folder. Only "not found" says there that the mailbox has none; any other failure throws.
    /// </summary>
    internal static IReadOnlyList<string?> MatchingInFolder(object session, dynamic store, int folderId, string subjectFragment)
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
                return []; // store without that default folder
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
                    return [];
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    throw new InvalidOperationException(
                        "Default folder " + folderId.ToString(CultureInfo.InvariantCulture) + " of the swept Exchange store would not open, asked twice ("
                        + ComObjects.DescribeFailure(ex) + "), so zero artifacts is not proven there.", ex);
                }

                if (resolved == null)
                {
                    return [];
                }
            }

            folder = resolved!;

            try
            {
                table = folder.GetTable(filter);
                List<string?> subjects = new();
                while (!(bool)table.EndOfTable)
                {
                    dynamic? row = null;
                    try
                    {
                        row = table.GetNextRow();
                        subjects.Add(TryRead<string>(() => (string?)row["Subject"]));
                    }
                    finally
                    {
                        Release(row);
                    }
                }

                return subjects;
            }
            catch (Exception ex) when (OutlookAI.Core.Com.OutlookComSession.IsComCallFailure(ex))
            {
                // Read with Items.Restrict below.
            }

            items = folder.Items;
            restricted = items.Restrict(filter);
            List<string?> found = new();
            int count = (int)restricted.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? item = null;
                try
                {
                    item = restricted[i];
                    found.Add(TryRead<string>(() => (string?)item.Subject));
                }
                finally
                {
                    Release(item);
                }
            }

            return found;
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
    /// <see cref="MatchingInFolder"/> finds, and when the tagged ones were made and last changed, in UTC. A filter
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

            int restricted = MatchingInFolder(session, store, folderId, subjectFragment).Count;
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
    /// One default folder's share of a cleanup. The folder is looked up without making it
    /// (<see cref="ResolveWithoutCreating"/>). One that the store does not have, or that could not be looked in, is
    /// skipped here; the count after every cleanup (<see cref="MatchingInFolder"/>) refuses to call the second one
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
                        && subject.Contains(uniqueMarker, StringComparison.Ordinal))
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
            + "not be proven to exist without asking Outlook for it, which on this kind of store would create it. "
            + "The zero-artifact sweep refuses to call a folder it could not look in empty - the store's PR_VALID_FOLDER_MASK "
            + "or its Inbox designations could not be read.";
    }
}
