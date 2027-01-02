// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for test folders: it makes one and files a mail of this run in it, lists them, and deletes them,
/// each only when everything in it was made by a recorded run.
/// </summary>
public static partial class LiveOutlookTestMailer
{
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
                RequireTagged(subject, uniqueMarker, "file the item");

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

        if (!IsStrongMarker(uniqueMarker))
        {
            return "Marker too weak for the cleanup to recognise the item.";
        }

        return null;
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
    /// Deletes every folder of the store whose name carries <see cref="TestFolderNamePrefix"/>, compared exactly, in which
    /// every item was made by a recorded run and every folder is a test folder too. It repeats until a fresh look finds
    /// none, and returns how many deletes were made. A folder with anything else in it stays with all it holds, the others
    /// go, and then this throws and says what stayed.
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
        List<string> stayed = new();
        for (int pass = 0; pass < 6; pass++)
        {
            stayed.Clear();
            int actionsThisPass = WithStore(
                storeDisplayName, "the test-folder clean-up", (ns, store) => (int)RemoveTestFoldersOnce((object)ns, (object)store, stayed));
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
            throw new InvalidOperationException(stayed.Count == 0
                ? "Test folders kept reappearing for the whole cleanup window - manual check required."
                : stayed.Count.ToString(CultureInfo.InvariantCulture) + " test folder(s) stay as they are, because what they hold is not all a "
                    + "recorded run's: " + string.Join("; ", stayed) + ". Look at them by hand before running again.");
        }

        if (left.EmptyInDeletedItems > 0)
        {
            // A folder that was made and deleted in one session of Outlook can stay in Deleted Items until Outlook is
            // started again. It is empty, so it holds no test item and no real mail. It is reported and does not fail
            // the run; the cleanup of a later run takes it.
            Console.WriteLine(
                $"[cleanup] {left.EmptyInDeletedItems} empty test folder(s) wedged in Deleted Items until Outlook restarts "
                + "(documented same-session limitation) - no items involved.");
        }

        return total;
    }

    /// <summary>
    /// One pass of <see cref="DeleteTestFolders"/> over an open store. Returns how many deletes were made, and adds to
    /// <paramref name="stayed"/> what each folder holds that it stays for, in counts. A folder that Outlook does not read
    /// stays too, and the next pass looks at it again.
    /// </summary>
    internal static int RemoveTestFoldersOnce(object session, object store, List<string> stayed)
    {
        dynamic ns = session;
        dynamic? root = null;
        int actions = 0;
        try
        {
            string storeId = (string)((dynamic)store).StoreID;
            root = ((dynamic)store).GetRootFolder();
            List<(string EntryId, string Name, int Depth)> matches = new();
            CollectTestFolders(root, matches, 0);

            // The deepest first: a folder cannot be removed while a test folder in it still stands.
            foreach ((string entryId, string _, int _) in matches.OrderByDescending(m => m.Depth))
            {
                dynamic? folder = null;
                try
                {
                    folder = ns.GetFolderFromID(entryId, storeId);
                    if (RefuseTestFolderChange((string?)folder.Name, null, null) != null)
                    {
                        continue; // another name since the walk
                    }

                    string? others = HoldsOthers((object)folder, testFoldersToo: false);
                    if (others != null)
                    {
                        stayed.Add(others);
                        continue;
                    }

                    EvictItemsViaInbox(store, (object)folder); // nothing is deleted inside the test folder
                    actions += RemoveEmptyTestFolder(store, folder, entryId);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    // Gone already, or refused while the mailbox synchronizes.
                }
                finally
                {
                    Release(folder);
                }
            }

            return actions;
        }
        finally
        {
            Release(root);
        }
    }

    /// <summary>
    /// What a test folder holds that keeps it from being deleted, or null: an item that no recorded run made, and a folder
    /// in it that is no test folder, or with <paramref name="testFoldersToo"/> any folder. Counts only, never a subject.
    /// Throws when Outlook does not read it.
    /// </summary>
    private static string? HoldsOthers(object folder, bool testFoldersToo)
    {
        int items = CountIn((object)((dynamic)folder).Items, item => !IsOfARecordedRun(item));
        int folders = CountIn(
            (object)((dynamic)folder).Folders, child => testFoldersToo || RefuseTestFolderChange((string?)((dynamic)child).Name, null, null) != null);
        return items + folders == 0
            ? null
            : items.ToString(CultureInfo.InvariantCulture) + " item(s) that no recorded run made and " + folders.ToString(CultureInfo.InvariantCulture)
                + " folder(s) that " + (testFoldersToo ? "stand in it" : "are no test folder");
    }

    /// <summary>How many of a collection's members <paramref name="counts"/> says yes to. Releases each, and the collection.</summary>
    private static int CountIn(object collection, Func<object, bool> counts)
    {
        try
        {
            dynamic all = collection;
            int found = 0;
            int count = (int)all.Count;
            for (int i = 1; i <= count; i++)
            {
                object? one = null;
                try
                {
                    one = all[i];
                    found += counts(one!) ? 1 : 0;
                }
                finally
                {
                    Release(one);
                }
            }

            return found;
        }
        finally
        {
            Release(collection);
        }
    }

    /// <summary>Whether one text of an opened item carries the tag and the marker of this run or of a recorded earlier one.</summary>
    private static bool IsOfARecordedRun(object item) =>
        TagTextsOf(item).Any(text => LiveRunMarker.IsOfARecordedRun(text, LiveRunMarker.Current, LiveRunMarker.Prior));

    /// <summary>
    /// Moves every item of a recorded run out of a test folder, to the Inbox, a contact to Contacts and an appointment to
    /// the Calendar, and deletes it there (<see cref="DeleteTestFolders"/> says why). Each item is looked at again before
    /// it is moved, and what the move gave back before it is deleted.
    /// </summary>
    private static void EvictItemsViaInbox(object store, object folder)
    {
        object? inbox = null;
        dynamic? items = null;
        try
        {
            inbox = PermanentFolderFor(store, folder);
            items = ((dynamic)folder).Items;
            int count = items.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic? item = null;
                dynamic? moved = null;
                try
                {
                    item = items[i];
                    if (!IsOfARecordedRun((object)item))
                    {
                        continue;
                    }

                    moved = item.Move((dynamic)inbox);
                    if (IsOfARecordedRun((object)moved))
                    {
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
    /// Removes one empty folder that the tests made: from Deleted Items for good, with <c>Folders.Remove</c>; from
    /// anywhere else to Deleted Items, where the next pass finds it. Returns how many deletes were made: none for a folder
    /// that holds an item or a folder, because a delete takes those with it. The caller asks the write guard first.
    /// </summary>
    internal static int RemoveEmptyTestFolder(dynamic store, dynamic folder, string folderEntryId)
    {
        if (CountIn((object)folder.Items, _ => true) + CountIn((object)folder.Folders, _ => true) != 0)
        {
            return 0;
        }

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
}

/// <summary>
/// What <see cref="LiveOutlookTestMailer.FileTaggedItemInNewTestFolder"/> did: whether Outlook made the folder, its
/// name and the item's new EntryID; or Outlook's refusal, with the item left where it was.
/// </summary>
public sealed record TestFolderFiling(
    bool FolderCreated, string? FolderName, string? FolderEntryId, string? NewItemEntryId, string? Error);
