// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for the identity of stores and folders: it reads their ids, and renames, moves and deletes a test
/// folder to see what becomes of its id.
/// </summary>
public static partial class LiveOutlookTestMailer
{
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
                    ReadOrSayWhy(() => (string?)store.FilePath),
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
                    ReadOrSayWhy(() => (string?)folder.FolderPath) ?? string.Empty,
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
                    return (true, (string?)folder.Name, ReadOrSayWhy(() => (string?)folder.FolderPath), (string?)null);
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
            return FindFolderIn((object)ns, (string)store.StoreID, parentEntryId, childName);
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
                string? sameObject = ReadOrSayWhy(() => (string?)folder.EntryID);
                Release(newParent); // it can still list its folders as they were
                newParent = null;
                return new TestFolderChange(
                    folderEntryId, sameObject, FindMovedFolder((object)ns, storeId, newParentEntryId, name), name, null);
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
    /// <see cref="TestFolderNamePrefix"/> and holds nothing but items of a recorded run. <see cref="DeleteTestFolders"/>
    /// removes it from Deleted Items.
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
                string storeId = (string)store.StoreID;
                folder = ns.GetFolderFromID(folderEntryId, storeId);
                string name = (string)folder.Name;
                string? live = RefuseTestFolderChange(name, null, null);
                if (live != null)
                {
                    throw new InvalidOperationException(live);
                }

                string? others = HoldsOthers((object)folder, testFoldersToo: true);
                if (others != null)
                {
                    throw new InvalidOperationException("Refusing to delete the test folder: it holds " + others + ".");
                }

                folder.Delete();
                deletedItems = store.GetDefaultFolder(3); // olFolderDeletedItems
                string deletedItemsEntryId = (string)deletedItems.EntryID;
                Release(deletedItems);
                deletedItems = null;
                return new TestFolderChange(
                    folderEntryId, null, FindMovedFolder((object)ns, storeId, deletedItemsEntryId, name), name, null);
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

    /// <summary>The ID of the folder <paramref name="childName"/> in the folder <paramref name="parentEntryId"/>, or null.</summary>
    internal static string? FindFolderIn(object session, string storeId, string parentEntryId, string childName)
    {
        dynamic? parent = null;
        try
        {
            parent = ((dynamic)session).GetFolderFromID(parentEntryId, storeId);
            return FindChildEntryId((object)parent, childName);
        }
        finally
        {
            Release(parent);
        }
    }

    /// <summary>
    /// The same for a folder that was just moved there. For a moment Outlook can list the folders as they were before the move,
    /// so the parent is opened anew and looked in again until the folder is there.
    /// </summary>
    internal static string? FindMovedFolder(object session, string storeId, string parentEntryId, string childName)
    {
        return LookAgain(() => FindFolderIn(session, storeId, parentEntryId, childName));
    }

    /// <summary>What <paramref name="look"/> finds, asked again every half second while it finds nothing, for five seconds at most.</summary>
    internal static T? LookAgain<T>(Func<T?> look)
        where T : class
    {
        T? found = look();
        for (int again = 0; found == null && again < 10; again++)
        {
            Thread.Sleep(500);
            found = look();
        }

        return found;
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
                try
                {
                    child = children[i];
                    items = child.Items;
                    listing.Add(new FolderListing(
                        (string)child.EntryID,
                        (string)child.Name,
                        ReadOrSayWhy(() => (string?)child.FolderPath) ?? string.Empty,
                        depth,
                        (int)items.Count));
                    CollectFolderListing(child, listing, depth + 1, maxFolders, maxDepth);
                }
                catch (COMException)
                {
                }
                finally
                {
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
}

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
    string EntryId, string Name, string FolderPath, int Depth, int ItemCount);

/// <summary>
/// What a change of a test folder did to its ID: the ID it was changed by, the one that the same object gave
/// afterwards, the one found afterwards, and the name; or the refusal.
/// </summary>
public sealed record TestFolderChange(
    string EntryIdBefore, string? EntryIdOnSameObject, string? EntryIdAfter, string? Name, string? Error);
