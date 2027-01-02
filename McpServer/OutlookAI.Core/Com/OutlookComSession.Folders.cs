// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Folders: listing them, describing one, finding one by its path, and making one.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// Every folder of the stores asked for, with its number of items and unread items. The order is always the
        /// same, so that a page can be taken from it by its position: stores by name, and below each folder its
        /// subfolders by name, without regard to capitals. <paramref name="absoluteWalkCap"/> ends the walk in a
        /// mailbox with an extreme number of folders; MailService cuts the pages.
        /// </summary>
        public ComFolderTree ListFolders(string? storeEntryId, int absoluteWalkCap)
        {
            EnsureNotDisposed();
            if (absoluteWalkCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(absoluteWalkCap));
            }

            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComFolderInfo> result = new List<ComFolderInfo>();
                List<ComNotRead> notRead = new List<ComNotRead>();
                bool capReached = false;
                object stores = ns.Stores;
                List<(string Name, int Index)> storeOrder = new List<(string, int)>();
                List<ComStoreRoot> walkedStores = new List<ComStoreRoot>();
                List<ComStoreRoot> unopenedStores = new List<ComStoreRoot>();
                int unnamed = 0;
                try
                {
                    // Each store is opened once, because every try at one that does not open costs time.
                    using HeldStores held = HoldStoreEntries(stores);

                    // Exchange can add an online entry for a mailbox that the profile already has as a cached store,
                    // with the same StoreID. StoreTwins picks one of the two, and only that one is listed.
                    for (int k = 0; k < held.Entries.Count; k++)
                    {
                        if (held.KeptEntryOf[k] >= 0)
                        {
                            continue;
                        }

                        ComStoreDetail entry = held.Entries[k];

                        // This store has no tree to walk.
                        if (entry.OpenFailure != null)
                        {
                            unopenedStores.Add(new ComStoreRoot(
                                entry.DisplayName, null, null, nameUnreadable: true, openFailure: entry.OpenFailure));
                            continue;
                        }

                        // Compared by entry id: two stores can have the same name, and a store can have none.
                        if (storeEntryId != null
                            && !string.Equals(entry.StoreId, storeEntryId, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        if (entry.NameUnreadable)
                        {
                            // Its folders are listed under a label, and the answer says that the label is no name.
                            unnamed++;
                        }

                        storeOrder.Add((entry.DisplayName, k));
                    }

                    SettleStoreAskedFor(storeEntryId, storeOrder.Count > 0, unopenedStores, notRead);

                    // Stores of the same name keep the order of the profile. The same comparison sorts the subfolders.
                    storeOrder.Sort(CompareSiblings);

                    foreach ((string name, int index) in storeOrder)
                    {
                        if (result.Count >= absoluteWalkCap)
                        {
                            // The stores after this one are not walked, so whole trees are missing from the answer.
                            capReached = true;
                            break;
                        }

                        object store = held.Objects[index]!;
                        object? root = null;
                        try
                        {
                            ComStoreDetail walked = held.Entries[index];
                            root = ((dynamic)store).GetRootFolder();
                            walkedStores.Add(new ComStoreRoot(
                                name, walked.StoreId.Length == 0 ? null : walked.StoreId, TryReadFolderEntryId(root!), walked.NameUnreadable));
                            capReached |= ListFrom(root!, name, absoluteWalkCap, result, notRead);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            notRead.Add(new ComNotRead(name, null, StoreOpenFailures.Describe(DescribeComFailure(ex))));
                        }
                        finally
                        {
                            Release(root);
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return new ComFolderTree(
                    result, capReached, unnamed, walkedStores, unopenedStores, notRead);
            });
        }

        /// <summary>
        /// What a listing of one store says of the stores that did not open. Nothing when that store did, because they are
        /// other ones. When no store that opened has the id, it can be one of them, and the store itself was not read. Pure.
        /// </summary>
        internal static void SettleStoreAskedFor(string? storeEntryId, bool found, List<ComStoreRoot> unopened, List<ComNotRead> notRead)
        {
            if (storeEntryId == null)
            {
                return;
            }

            if (found)
            {
                unopened.Clear();
            }
            else
            {
                notRead.Add(new ComNotRead(null, null, NoMailboxWithThisId));
            }
        }

        /// <summary>Said of a mailbox that was asked for and is not among those Outlook has open.</summary>
        private const string NoMailboxWithThisId = "Outlook has no mailbox open with this id";

        /// <summary>
        /// Adds every folder of one store below its top folder, in the order that <see cref="ListFolders"/> gives, and
        /// names what does not open. Runs on the STA thread; internal so that a test can hand it folders of its own.
        /// </summary>
        /// <returns>Whether the cap ended it.</returns>
        internal static bool ListFrom(object root, string storeDisplayName, int absoluteWalkCap, List<ComFolderInfo> result, List<ComNotRead> notRead)
        {
            FolderWalk walk = new FolderWalk(
                folder =>
                {
                    result.Add(new ComFolderInfo(
                        storeDisplayName, folder.Path, folder.Facts.Name, folder.Facts.Items,
                        TryGetPropertyLong(folder.Folder, "http://schemas.microsoft.com/mapi/proptag/0x36030003"), folder.Facts.EntryId));
                    return true;
                },
                () => result.Count < absoluteWalkCap,
                byName: true,
                mailbox: storeDisplayName);
            walk.Below(root);
            notRead.AddRange(walk.NotRead);
            return walk.LeftOut > 0;
        }

        /// <summary>
        /// The names of all folders of one store. Needed for a shared mailbox and for an item that the index has under
        /// its folder's name alone: the index leaves out the folders above it there.
        /// </summary>
        public ComFolderPathList ListFolderPaths(string storeDisplayName, string? storeEntryId, int absoluteWalkCap)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            if (absoluteWalkCap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(absoluteWalkCap));
            }

            return _runner.Run(() =>
            {
                object? store = null;
                object? root = null;
                try
                {
                    store = FindStore(storeDisplayName, storeEntryId, out _);
                    root = store == null ? null : ((dynamic)store).GetRootFolder();
                    return root == null ? new ComFolderPathList(Array.Empty<IReadOnlyList<string>>()) : PathsFrom(root, absoluteWalkCap);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    return new ComFolderPathList(Array.Empty<IReadOnlyList<string>>(), incomplete: true);
                }
                finally
                {
                    Release(root);
                    Release(store);
                }
            });
        }

        /// <summary>
        /// The names of the folders below this one. Runs on the STA thread; internal so that a test can hand it folders
        /// of its own.
        /// </summary>
        internal static ComFolderPathList PathsFrom(object root, int absoluteWalkCap)
        {
            List<IReadOnlyList<string>> names = new List<IReadOnlyList<string>>();
            FolderWalk walk = new FolderWalk(
                folder =>
                {
                    names.Add(folder.Names);
                    return true;
                },
                () => names.Count < absoluteWalkCap);
            walk.Below(root);
            return new ComFolderPathList(names, walk.LeftOut > 0 || walk.NotRead.Count > 0);
        }

        /// <summary>
        /// How deep a <see cref="FolderWalk"/> goes. A tree without an end would overflow the stack, which ends the
        /// process.
        /// </summary>
        public const int FolderWalkDepthGuard = 64;

        /// <summary>
        /// The order of folders and stores in a listing: by name, without regard to capitals, and then by position. Two
        /// folders side by side can have the same name. Without the position they could change places between two pages
        /// of <c>list_folders</c>, and one would be listed twice and the other never.
        /// </summary>
        public static int CompareSiblings((string Name, int Index) a, (string Name, int Index) b)
        {
            int byName = string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            return byName != 0 ? byName : a.Index.CompareTo(b.Index);
        }

        /// <summary>
        /// The subfolders of a folder with their own names; the name is null when it did not read. The caller releases
        /// every folder returned. <paramref name="allRead"/> is false when a subfolder or a name did not read: then a
        /// name that is not in the list can exist all the same. Runs on the STA thread.
        /// </summary>
        private static IReadOnlyList<(string? Name, object Folder)> ReadChildFolders(object folder, out bool allRead)
        {
            allRead = true;
            List<(string? Name, object Folder)> result = new List<(string? Name, object Folder)>();
            object? children = null;
            try
            {
                children = ((dynamic)folder).Folders;
                dynamic all = children!;
                int count = all.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? child = null;
                    try
                    {
                        child = all[i];
                        if (child != null)
                        {
                            object held = child;
                            string? name = TryGetString(() => (string?)((dynamic)held).Name);
                            allRead &= name != null;
                            result.Add((name, held));
                            child = null;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        allRead = false;
                    }
                    finally
                    {
                        Release(child);
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                allRead = false;
            }
            finally
            {
                Release(children);
            }

            return result;
        }

        /// <summary>
        /// Walks from a store's top folder along the names in <paramref name="folderPath"/> and returns the folder,
        /// which the caller releases; an empty path gives the top folder. Returns null with a reason that names nothing
        /// of the mailbox. Runs on the STA thread.
        /// </summary>
        private object? WalkToFolder(string storeDisplayName, IReadOnlyList<string> folderPath, out string? error, string? storeEntryId = null)
        {
            dynamic? store = FindStore(storeDisplayName, storeEntryId, out error);
            if (store == null)
            {
                return null;
            }

            object? currentFolder;
            try
            {
                currentFolder = store.GetRootFolder();
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                error = "RootFolderUnavailable";
                return null;
            }
            finally
            {
                Release(store);
            }

            foreach (string segment in folderPath)
            {
                object? next = null;
                dynamic folders = ((dynamic)currentFolder!).Folders;
                try
                {
                    next = folders[segment];
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    error = "FolderNotFound";
                    Release(currentFolder);
                    return null;
                }
                finally
                {
                    Release(folders);
                }

                Release(currentFolder);
                currentFolder = next;
            }

            return currentFolder;
        }

        /// <summary>
        /// Opens a folder by its entry id. Without a store's id, <c>GetFolderFromID</c> opens the folders of data
        /// files, but a shared mailbox needs its own store's id, so each store's is tried last. The caller releases the
        /// folder; null when nothing opens it. Makes nothing. Runs on the STA thread.
        /// </summary>
        private static object? OpenFolderByEntryId(dynamic ns, string folderEntryId, string? storeEntryIdHint)
        {
            if (!string.IsNullOrEmpty(storeEntryIdHint))
            {
                try
                {
                    return ns.GetFolderFromID(folderEntryId, storeEntryIdHint);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                }
            }

            try
            {
                return ns.GetFolderFromID(folderEntryId);
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }

            object? stores = null;
            try
            {
                stores = ns.Stores;

                foreach (StoreSlot slot in StoreWalker.Walk(stores!))
                {
                    if (!slot.Opened)
                    {
                        continue;
                    }

                    object probe = slot.Store!;
                    string? storeId = TryGetString(() => (string?)((dynamic)probe).StoreID);
                    if (string.IsNullOrEmpty(storeId)
                        || string.Equals(storeId, storeEntryIdHint, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    try
                    {
                        return ns.GetFolderFromID(folderEntryId, storeId);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                    }
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(stores);
            }

            return null;
        }

        private static string? TryReadFolderEntryId(object folder) => TryGetString(() => (string?)((dynamic)folder).EntryID);

        /// <summary>Reads one folder by its entry id, and whether a mail may be moved into it. Makes nothing.</summary>
        public ComFolderDetail? TryDescribeFolder(string folderEntryId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId))
            {
                throw new ArgumentException("Folder entry id must not be blank.", nameof(folderEntryId));
            }

            string? capturedError = null;
            ComFolderDetail? result = _runner.Run<ComFolderDetail?>(() =>
            {
                object? folder = OpenFolderByEntryId(_namespace!, folderEntryId, null);
                if (folder == null)
                {
                    capturedError = "FolderNotFound";
                    return null;
                }

                try
                {
                    ComFolderDetail? described = DescribeFolderObject(_namespace!, folder, out string? describeError);
                    capturedError = describeError;
                    return described;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// What the tools say of a folder: its names from the top folder down, its store, its counts, and whether mail
        /// may be moved into it. Null with an <paramref name="error"/> when its entry id does not read, or when no such
        /// folder exists. Runs on the STA thread.
        /// </summary>
        private static ComFolderDetail? DescribeFolderObject(object session, object folderObject, out string? error)
        {
            error = null;
            string? entryId = TryReadFolderEntryId(folderObject);
            if (entryId == null)
            {
                error = "FolderUnreadable";
                return null;
            }

            // A cached Exchange store does not refuse an id that no folder has. It gives an empty object with that id,
            // without a name or a parent, which would pass for the top folder, and a search in it would cover the whole
            // mailbox. Every real folder has a record key, and this object has none.
            if (FolderHasRecordKey(folderObject) == false)
            {
                error = "FolderNotFound";
                return null;
            }

            string name = TryGetString(() => (string?)((dynamic)folderObject).Name) ?? string.Empty;
            int? defaultItemType = ComObjects.TryGetValue(() => (int)((dynamic)folderObject).DefaultItemType);

            long? itemCount = TryGetPropertyLong(folderObject, "http://schemas.microsoft.com/mapi/proptag/0x36020003");
            long? unread = TryGetPropertyLong(folderObject, "http://schemas.microsoft.com/mapi/proptag/0x36030003");

            object? store = null;
            try
            {
                store = ((dynamic)folderObject).Store;
                object storeObject = store!;
                string storeName = TryGetString(() => (string?)((dynamic)storeObject).DisplayName) ?? string.Empty;
                string? storeEntryId = TryGetString(() => (string?)((dynamic)storeObject).StoreID);
                TryReadRootFolder(storeObject, out _, out string? rootEntryId);
                (List<string> segments, bool complete, bool shared) = ReadPathSegments(
                    folderObject, entryId, rootEntryId, checkSiblings: true);
                bool isRoot = SameId(rootEntryId, entryId);
                string? refused = TargetRefusal(storeObject, session, folderObject, entryId, defaultItemType == 0);
                return new ComFolderDetail(
                    entryId, name, segments, storeName, storeEntryId, rootEntryId, defaultItemType, itemCount, unread, isRoot,
                    refused, complete, shared,
                    HoldsMailToSend(new ComSpecialFolderStore(storeObject, session, storeEntryId), folderObject, entryId, typeRead: defaultItemType != null, refused));
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// Whether a folder is the Outbox, or Drafts or below it; null when that cannot be told.
        /// <paramref name="refusedAsTarget"/> is what <see cref="TargetRefusal"/> said of it. That has looked for the
        /// Outbox already, unless the folder is not for mail or, by <paramref name="typeRead"/>, its type did not read.
        /// Runs on the STA thread.
        /// </summary>
        private static bool? HoldsMailToSend(ISpecialFolderStore special, object folderObject, string entryId, bool typeRead, string? refusedAsTarget)
        {
            if (refusedAsTarget == SpecialFolderGuards.TargetIsOutbox)
            {
                return true;
            }

            switch (SpecialFolderGuards.DraftsFolderRefusal(
                special, draftsEntryId => SpecialFolderGuards.IsOrIsUnder(special, folderObject, entryId, draftsEntryId)))
            {
                case null:
                    return true;
                case SpecialFolderGuards.NotInDraftsFolder when typeRead && refusedAsTarget != SpecialFolderGuards.TargetGuardUnreadable:
                    return false;
                default:
                    return null;
            }
        }

        /// <summary>PR_RECORD_KEY, which every folder has.</summary>
        private const string RecordKeySchema = "http://schemas.microsoft.com/mapi/proptag/0x0FF90102";

        /// <summary>
        /// Whether the folder that Outlook opened exists: false for the empty object that a cached Exchange store gives
        /// for an id no folder has, and null when the property did not read, which tells nothing. Runs on the STA
        /// thread.
        /// </summary>
        private static bool? FolderHasRecordKey(object folderObject)
        {
            PropertyRead key = ComSpecialFolderStore.ReadProperty(folderObject, RecordKeySchema);
            return key.Status == PropertyReadStatus.Failed ? (bool?)null : key.Value != null;
        }

        /// <summary>
        /// The names from a store's top folder down to this folder, without the top folder. They are read by going up
        /// through <c>Parent</c>, because <c>FolderPath</c> writes some characters in a name as codes. It ends at the
        /// folder <paramref name="rootEntryId"/>, or, when that is not known, where the parent has no entry id.
        /// Complete is false when it did not get there: a parent did not answer, or the folder is more than
        /// <see cref="FolderWalkDepthGuard"/> deep. Runs on the STA thread.
        /// </summary>
        /// <param name="checkSiblings">
        /// Whether Shared has to say that a folder on the way has a sibling of the same name.
        /// </param>
        private static (List<string> Segments, bool Complete, bool Shared) ReadPathSegments(
            object folderObject, string folderEntryId, string? rootEntryId, bool checkSiblings = false)
        {
            List<string> names = new List<string>();
            bool shared = false;
            object? above = null;
            try
            {
                object current = folderObject;
                string? currentEntryId = folderEntryId;
                for (int depth = 0; depth <= FolderWalkDepthGuard; depth++)
                {
                    if (SameId(rootEntryId, currentEntryId))
                    {
                        names.Reverse();
                        return (names, true, shared);
                    }

                    object here = current;
                    string? name = TryGetString(() => (string?)((dynamic)here).Name);
                    object? up = null;
                    try
                    {
                        up = ((dynamic)here).Parent;
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        up = null;
                    }

                    string? upEntryId = up == null ? null : TryReadFolderEntryId(up);
                    if (upEntryId == null)
                    {
                        // Above the top folder stands the session, which has no entry id. When the top folder is known
                        // and did not match, the walk stopped short.
                        Release(up);
                        names.Reverse();
                        return (names, rootEntryId == null, shared);
                    }

                    // Two folders of one name side by side have the same address in the index, so a search in one
                    // covers both.
                    if (checkSiblings && !shared && name != null)
                    {
                        shared = HasSameNamedSibling(up!, name, currentEntryId!);
                    }

                    names.Add(name ?? string.Empty);
                    Release(above);
                    above = up;
                    current = up!;
                    currentEntryId = upEntryId;
                }

                names.Reverse();
                return (names, false, shared);
            }
            finally
            {
                Release(above);
            }
        }

        /// <summary>
        /// Whether <paramref name="parentObject"/> has another subfolder than <paramref name="ownEntryId"/> that is
        /// called <paramref name="name"/>, without regard to capitals. False when the subfolders do not read. Runs on
        /// the STA thread.
        /// </summary>
        private static bool HasSameNamedSibling(object parentObject, string name, string ownEntryId)
        {
            object? children = null;
            try
            {
                children = ((dynamic)parentObject).Folders;
                dynamic all = children!;
                int count = all.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? child = null;
                    try
                    {
                        child = all[i];
                        object probe = child!;
                        string? childName = TryGetString(() => (string?)((dynamic)probe).Name);
                        if (string.Equals(childName, name, StringComparison.OrdinalIgnoreCase)
                            && !SameId(TryReadFolderEntryId(probe), ownEntryId))
                        {
                            return true;
                        }
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                    }
                    finally
                    {
                        Release(child);
                    }
                }

                return false;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                return false;
            }
            finally
            {
                Release(children);
            }
        }

        /// <summary>
        /// A folder's path within its store, from <c>Folder.FolderPath</c>: <c>\\Store name\A\B</c> gives <c>A/B</c>,
        /// and the top folder an empty text. <c>FolderPath</c> writes the characters <c>%</c>, <c>\</c> and <c>/</c> in
        /// a name as <c>%25</c>, <c>%5C</c> and <c>%2F</c>, and this undoes that, so that a folder called <c>a/b</c>
        /// reads the same here as in list_folders.
        /// </summary>
        public static string ToStoreRelativeFolderPath(string? folderPath, string? storeDisplayName)
        {
            if (string.IsNullOrEmpty(folderPath))
            {
                return string.Empty;
            }

            string path = folderPath!;
            if (path.StartsWith("\\\\", StringComparison.Ordinal))
            {
                path = path.Substring(2);
                bool stripped = false;
                if (!string.IsNullOrEmpty(storeDisplayName)
                    && path.StartsWith(storeDisplayName!, StringComparison.OrdinalIgnoreCase))
                {
                    string remainder = path.Substring(storeDisplayName!.Length);

                    // Only a whole first part: one store's name can be the start of another's.
                    if (remainder.Length == 0 || remainder[0] == '\\')
                    {
                        path = remainder;
                        stripped = true;
                    }
                }

                if (!stripped)
                {
                    // Not the name of this store: take the first part off all the same.
                    int firstSeparator = path.IndexOf('\\');
                    path = firstSeparator < 0 ? string.Empty : path.Substring(firstSeparator);
                }
            }

            string relative = path.TrimStart('\\');
            if (relative.IndexOf('%') < 0)
            {
                return relative.Replace('\\', '/');
            }

            string[] names = relative.Split('\\');
            for (int i = 0; i < names.Length; i++)
            {
                names[i] = UnescapeFolderPathName(names[i]);
            }

            return string.Join("/", names);
        }

        /// <summary>
        /// One name from a <c>Folder.FolderPath</c> as the folder has it. Only <c>%25</c>, <c>%5C</c> and <c>%2F</c>
        /// are undone, because Outlook writes no other character that way.
        /// </summary>
        public static string UnescapeFolderPathName(string? name)
        {
            if (string.IsNullOrEmpty(name) || name!.IndexOf('%') < 0)
            {
                return name ?? string.Empty;
            }

            StringBuilder unescaped = new StringBuilder(name.Length);
            for (int i = 0; i < name.Length; i++)
            {
                if (name[i] == '%' && i + 2 < name.Length)
                {
                    string code = name.Substring(i + 1, 2);
                    char? decoded = string.Equals(code, "25", StringComparison.Ordinal) ? '%'
                        : string.Equals(code, "5C", StringComparison.OrdinalIgnoreCase) ? '\\'
                        : string.Equals(code, "2F", StringComparison.OrdinalIgnoreCase) ? '/'
                        : (char?)null;
                    if (decoded.HasValue)
                    {
                        _ = unescaped.Append(decoded.Value);
                        i += 2;
                        continue;
                    }
                }

                _ = unescaped.Append(name[i]);
            }

            return unescaped.ToString();
        }

        /// <summary>
        /// For create_folder: makes one folder directly below another, for mail below a mail folder and for contacts
        /// below a contacts folder (<see cref="ChildFolderType"/>). A <c>/</c> in <paramref name="name"/> is part of
        /// the name.
        /// <para>
        /// Everything is checked before anything is made: that the parent opens, that it may be a parent (the same
        /// refusals as for a move), and that it has no subfolder of this name, which Outlook compares without regard to
        /// capitals. When the subfolders did not all read, the name may be taken, and that is refused too.
        /// <see cref="AddChildFolder"/> has the tokens, and says what it means when <c>Folders.Add</c> fails.
        /// </para>
        /// </summary>
        public ComFolderDetail? TryCreateFolder(string parentFolderEntryId, string name, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(parentFolderEntryId))
            {
                throw new ArgumentException("Parent folder entry id must not be blank.", nameof(parentFolderEntryId));
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("Folder name must not be blank.", nameof(name));
            }

            string? capturedError = null;
            ComFolderDetail? result = _runner.Run<ComFolderDetail?>(() =>
            {
                object session = _namespace!;
                object? parent = null;
                object? store = null;
                object? children = null;
                object? created = null;
                try
                {
                    parent = OpenFolderByEntryId(_namespace!, parentFolderEntryId, null);
                    if (parent == null)
                    {
                        capturedError = ComErrorTokens.ParentFolderNotFound;
                        return null;
                    }

                    object parentFolder = parent;

                    // A cached Exchange store opens an id that no folder has as an empty object (DescribeFolderObject).
                    if (FolderHasRecordKey(parentFolder) == false)
                    {
                        capturedError = ComErrorTokens.ParentFolderNotFound;
                        return null;
                    }

                    string parentEntryId = TryReadFolderEntryId(parentFolder) ?? parentFolderEntryId;
                    int? itemType = ComObjects.TryGetValue(() => (int)((dynamic)parentFolder).DefaultItemType);
                    int? childType = ChildFolderType(parentFolder, itemType);
                    store = ((dynamic)parentFolder).Store;
                    string? refusal = TargetRefusal(store!, session, parentFolder, parentEntryId, childType.HasValue);
                    if (refusal != null)
                    {
                        capturedError = refusal;
                        return null;
                    }

                    children = ((dynamic)parentFolder).Folders;
                    (object? made, string? madeAnyway, string? addError) = AddChildFolder(children!, name, childType!.Value);
                    if (addError != null)
                    {
                        capturedError = addError;
                        return null;
                    }

                    // From here on the folder exists, and every failure has to say so.
                    capturedError = ComErrorTokens.With(ComErrorTokens.CreatedUnreadable, madeAnyway);
                    created = made;
                    if (created == null)
                    {
                        // Folders.Add failed and the folder is there all the same. There was none of this name just
                        // before, so this call made it.
                        created = OpenFolderByEntryId(_namespace!, madeAnyway!, null);
                        if (created == null)
                        {
                            return null;
                        }
                    }

                    capturedError = ComErrorTokens.With(ComErrorTokens.CreatedUnreadable, TryReadFolderEntryId(created!) ?? madeAnyway);
                    ComFolderDetail? described = DescribeFolderObject(session, created!, out _);
                    if (described != null)
                    {
                        capturedError = null;
                    }

                    return described;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // AddChildFolder reports its own failures, so this one came before it, or after it and is reported
                    // above.
                    capturedError ??= FailureOfChange(started: false, ex);
                    return null;
                }
                finally
                {
                    Release(created);
                    Release(children);
                    Release(store);
                    Release(parent);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The type for a mail folder in <c>Folders.Add</c> (<c>olFolderInbox</c>).</summary>
        internal const int OlFolderMailType = 6;

        /// <summary>The type for a contacts folder in <c>Folders.Add</c> (<c>olFolderContacts</c>).</summary>
        internal const int OlFolderContactsType = 10;

        /// <summary>
        /// The type of the folders that create_folder makes below this one: mail below a mail folder, contacts below a
        /// contacts folder that is not one of Outlook's hidden ones, and null for any other, below which it makes none.
        /// Runs on the STA thread.
        /// </summary>
        internal static int? ChildFolderType(object parentFolder, int? defaultItemType)
        {
            switch (defaultItemType)
            {
                case 0:
                    return OlFolderMailType;
                case 2:
                    FolderFacts parent = ReadFolderFacts(parentFolder);
                    return parent.IsContactsFolder && !parent.Hidden ? OlFolderContactsType : (int?)null;
                default:
                    return null;
            }
        }

        /// <summary>
        /// What a search for one name among a folder's subfolders found (<see cref="FindChildFolder"/>).
        /// </summary>
        internal enum ChildFolderLookupKind
        {
            /// <summary>Every subfolder was read, and none has the name.</summary>
            Absent,

            /// <summary>A subfolder has the name. Its entry id comes with it when that read.</summary>
            Found,

            /// <summary>None that was read has the name, but not all were read, so there may be one.</summary>
            Unreadable,
        }

        /// <summary>
        /// Looks for a subfolder by its name, compared as Outlook does when it refuses a second one: the whole name,
        /// without regard to capitals. It reads every name, because <c>Folders[name]</c> gives the wrong folder for a
        /// name with a <c>/</c> in it. When nothing was found and something did not read, the result is
        /// <see cref="ChildFolderLookupKind.Unreadable"/> with what did not read. Runs on the STA thread.
        /// </summary>
        /// <param name="folderCollection">The folder's <c>Folders</c>.</param>
        internal static (ChildFolderLookupKind Kind, string? EntryId, string? Unreadable) FindChildFolder(object folderCollection, string name)
        {
            dynamic children = folderCollection;
            int count;
            try
            {
                count = children.Count;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return (ChildFolderLookupKind.Unreadable, null, "the number of its folders: " + DescribeComFailure(ex));
            }

            string? unreadable = null;
            for (int i = 1; i <= count; i++)
            {
                object? child = null;
                try
                {
                    child = children[i];
                    object probe = child!;
                    string? childName = (string?)((dynamic)probe).Name;
                    if (childName == null)
                    {
                        unreadable ??= "the name of its folder " + i.ToString(CultureInfo.InvariantCulture) + " of " + count.ToString(CultureInfo.InvariantCulture);
                        continue;
                    }

                    if (string.Equals(childName, name, StringComparison.OrdinalIgnoreCase))
                    {
                        return (ChildFolderLookupKind.Found, TryReadFolderEntryId(probe), null);
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    unreadable ??= "its folder " + i.ToString(CultureInfo.InvariantCulture) + " of " + count.ToString(CultureInfo.InvariantCulture)
                        + ": " + DescribeComFailure(ex);
                }
                finally
                {
                    Release(child);
                }
            }

            return unreadable == null
                ? (ChildFolderLookupKind.Absent, null, null)
                : (ChildFolderLookupKind.Unreadable, null, unreadable);
        }

        /// <summary>
        /// Makes a subfolder when the name is free, and otherwise returns a token that says why not. The caller
        /// releases the folder. Runs on the STA thread.
        /// <para>
        /// Nothing is made when a subfolder has the name (<see cref="ComErrorTokens.FolderExists"/>), or when not all of
        /// them read (<see cref="ComErrorTokens.SiblingsUnreadable"/>). In the second case the name may be taken, and a
        /// folder found after a failed <c>Folders.Add</c> could be an old one.
        /// </para>
        /// <para>
        /// When <c>Folders.Add</c> fails, the subfolders are read again. None of this name:
        /// <see cref="ComErrorTokens.CreateFailed"/>. One of this name: this call made it, because there was none before,
        /// and its entry id is returned, or <see cref="ComErrorTokens.CreatedUnreadable"/> when that does not read. Not all
        /// read: <see cref="ComErrorTokens.CreateUnconfirmed"/>, because nobody can tell.
        /// </para>
        /// </summary>
        /// <param name="children">The <c>Folders</c> of the folder to make it in. A test passes a stand-in.</param>
        /// <param name="type">
        /// What the folder is for: <see cref="OlFolderMailType"/> or <see cref="OlFolderContactsType"/>.
        /// </param>
        internal static (object? Created, string? MadeAnywayEntryId, string? Error) AddChildFolder(object children, string name, int type = OlFolderMailType)
        {
            (ChildFolderLookupKind before, string? existingEntryId, string? unreadable) = FindChildFolder(children, name);
            if (before == ChildFolderLookupKind.Found)
            {
                return (null, null, ComErrorTokens.With(ComErrorTokens.FolderExists, existingEntryId));
            }

            if (before == ChildFolderLookupKind.Unreadable)
            {
                return (null, null, ComErrorTokens.With(ComErrorTokens.SiblingsUnreadable, unreadable));
            }

            try
            {
                object? created = ((dynamic)children).Add(name, type);
                return (created, null, null);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                string failure = DescribeComFailure(ex);
                (ChildFolderLookupKind after, string? madeEntryId, _) = FindChildFolder(children, name);
                switch (after)
                {
                    case ChildFolderLookupKind.Absent:
                        return (null, null, ComErrorTokens.With(ComErrorTokens.CreateFailed, failure));
                    case ChildFolderLookupKind.Found when madeEntryId != null:
                        return (null, madeEntryId, null);
                    case ChildFolderLookupKind.Found:
                        return (null, null, ComErrorTokens.With(ComErrorTokens.CreatedUnreadable, null));
                    default:
                        return (null, null, ComErrorTokens.With(ComErrorTokens.CreateUnconfirmed, failure));
                }
            }
        }
    }
}
