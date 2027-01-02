// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// An Outlook store as far as special folders go: which there are, where each is designated (the store's
/// PR_VALID_FOLDER_MASK for Inbox, Outbox, Deleted Items and Sent Items, the Inbox's properties for the rest), and what
/// <c>GetDefaultFolder</c> does for one that is missing: it makes the folder at the root and designates it, as Outlook does
/// for 23 and 39 and as MS-OXOSFLD 3.1.4.1 tells a client to. Every call is recorded.
/// </summary>
internal sealed class FakeStore : ISpecialFolderStore
{
    /// <summary>The account whose store most of the tests use.</summary>
    internal const string TierStore = "tier@vm.invalid";

    internal const string StoreId = "0000000038A1BB1005E5101AA1BB08002B2A56C20000";

    private readonly string _displayName;
    private readonly Dictionary<int, FakeFolder> _special = new Dictionary<int, FakeFolder>();
    private readonly Dictionary<string, FakeFolder> _byEntryId = new Dictionary<string, FakeFolder>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, string> _inboxDesignations = new Dictionary<int, string>();
    private readonly Dictionary<int, string> _persistData = new Dictionary<int, string>();
    private readonly Dictionary<int, string> _rootDesignations = new Dictionary<int, string>();
    private readonly List<string> _rootChildren = new List<string>();
    private FakeFolder? _trueRoot;
    private int _nextId = 0x100;

    private FakeStore(string displayName, int? exchangeStoreType)
    {
        _displayName = displayName;
        ExchangeStoreTypeValue = exchangeStoreType;
    }

    internal int? ExchangeStoreTypeValue { get; set; }

    internal PropertyReadStatus MaskRead { get; set; } = PropertyReadStatus.Found;

    internal PropertyReadStatus InboxDesignationRead { get; set; } = PropertyReadStatus.Found;

    /// <summary>Whether the store object does not say which folders it designates; its mask of folders still reads.</summary>
    internal bool StoreDesignationFails { get; set; }

    internal bool RootListingFails { get; set; }

    /// <summary>Whether its top folders list the first time and not after it.</summary>
    internal bool LaterRootListingsFail { get; set; }

    internal bool ArchiveCallAnswersNull { get; set; }

    /// <summary>
    /// Designate an Archive folder as Outlook does in a data file: in a PersistData block (0x800F) of the Inbox's
    /// PR_ADDITIONAL_REN_ENTRYIDS_EX, and not in PR_IPM_ARCHIVE_ENTRYID. Off unless a test asks for it.
    /// </summary>
    internal bool ArchiveDesignatedInPersistData { get; set; }

    /// <summary>
    /// The store's true root, the parent of the folders a person sees, can be reached through their top folder's
    /// PR_PARENT_ENTRYID, and a Drafts or Archive folder made in the store is designated on it. Outlook does that in a data
    /// file, and where there is an Inbox it designates the folder there too. Off unless a test asks for it.
    /// </summary>
    internal bool DesignatesOnTrueRoot { get; set; }

    /// <summary>How that PR_PARENT_ENTRYID reads when <see cref="DesignatesOnTrueRoot"/> is set.</summary>
    internal PropertyReadStatus TrueRootParentRead { get; set; } = PropertyReadStatus.Found;

    internal const string TrueRootEntryId = "0000000038A1BB1005E5101AA1BB08002B2A56C222010000";

    internal bool ArchiveCallAddsUnreturnedRootFolder { get; set; }

    internal int CreatedArchiveItemType { get; set; }

    internal HashSet<int> DesignatedOnStore { get; } = new HashSet<int>();

    /// <summary>Folder ids whose <c>GetDefaultFolder</c> call fails, the way a COM call does.</summary>
    internal HashSet<int> DefaultFolderCallFails { get; } = new HashSet<int>();

    /// <summary>Entry ids of folders that open but will not say their EntryID.</summary>
    internal HashSet<string> EntryIdUnreadable { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    internal List<int> GetDefaultFolderCalls { get; } = new List<int>();

    internal List<int> Created { get; } = new List<int>();

    internal int PropertyReads { get; private set; }

    internal int RootListings { get; private set; }

    internal int FolderCount => _byEntryId.Count;

    public int? ExchangeStoreType => ExchangeStoreTypeValue;

    /// <summary>A POP3 data file with 14 folders, and no Archive or Junk Email among them.</summary>
    internal static FakeStore PstWithoutArchiveOrJunk()
    {
        FakeStore store = new FakeStore(TierStore, StoreTypes.NotExchange);
        store.AddSpecial(SpecialFolders.OlFolderDeletedItems, "Deleted Items");
        store.AddSpecial(SpecialFolders.OlFolderInbox, "Inbox");
        store.AddSpecial(SpecialFolders.OlFolderOutbox, "Outbox");
        store.AddSpecial(SpecialFolders.OlFolderSentMail, "Sent Items");
        store.AddSpecial(SpecialFolders.OlFolderDrafts, "Drafts");
        foreach (string plain in new[] { "Calendar", "Contacts", "Journal", "Notes", "Tasks", "RSS Feeds", "Conversation History", "Search Folders", "Tier Plain" })
        {
            store.AddPlain(plain);
        }

        return store;
    }

    /// <summary>A data file that is no account's delivery store: Deleted Items and nothing else special.</summary>
    internal static FakeStore NonDeliveryPst()
    {
        FakeStore store = new FakeStore("Outlook Data File", StoreTypes.NotExchange);
        store.AddSpecial(SpecialFolders.OlFolderDeletedItems, "Deleted Items");
        store.AddPlain("Search Folders");
        return store;
    }

    /// <summary>A data file with no special folder at all, also no Deleted Items.</summary>
    internal static FakeStore WithoutSpecialFolders()
    {
        FakeStore store = new FakeStore("Bare Data File", StoreTypes.NotExchange);
        store.AddPlain("Search Folders");
        return store;
    }

    /// <summary>A primary Exchange mailbox: every default folder the server keeps is there.</summary>
    internal static FakeStore ExchangeMailbox()
    {
        FakeStore store = new FakeStore("someone@example.com", 0);
        foreach ((int id, string name) in new[]
        {
            (3, "Deleted Items"), (4, "Outbox"), (5, "Sent Items"), (6, "Inbox"), (16, "Drafts"), (23, "Junk Email"), (39, "Archive"),
        })
        {
            store.AddSpecial(id, name);
        }

        return store;
    }

    /// <summary>The store's top folder, above which stands the session.</summary>
    internal FakeFolder Root { get; } = new FakeFolder("0000000038A1BB1005E5101AA1BB08002B2A56C200000001", "Top", "\\\\Top", 0);

    private bool _rootUnreadable;

    private readonly HashSet<FakeFolder> _parentUnreadable = new HashSet<FakeFolder>();

    internal List<object> ParentsHandedOut { get; } = new List<object>();

    internal List<object> Released { get; } = new List<object>();

    internal FakeFolder Special(int folderId) => _special[folderId];

    /// <summary>From here on this does not read any more, of <paramref name="folder"/> or of the store.</summary>
    internal void Break(BrokenOnTheWayUp what, FakeFolder folder)
    {
        _ = what switch
        {
            BrokenOnTheWayUp.Parent => _parentUnreadable.Add(folder),
            BrokenOnTheWayUp.EntryId => EntryIdUnreadable.Add(folder.EntryId),
            _ => _rootUnreadable = true,
        };
    }

    public string? RootEntryId => _rootUnreadable || RootSaysAnotherId ? null : Root.EntryId;

    /// <summary>The store's root folder does not give the EntryID a walk up ends with.</summary>
    internal bool RootSaysAnotherId { get; set; }

    public bool IsSession(object parent) => !_rootUnreadable && parent is string;

    public object? ParentOf(object folder)
    {
        FakeFolder of = (FakeFolder)folder;
        if (_parentUnreadable.Contains(of))
        {
            return null;
        }

        object parent = (object?)of.Above ?? "the session";
        ParentsHandedOut.Add(parent);
        return parent;
    }

    internal string? EntryIdOfSpecial(int folderId)
    {
        return _special.TryGetValue(folderId, out FakeFolder? folder) ? folder.EntryId : null;
    }

    /// <summary>Adds a special folder, at the root unless another is given, designated where a store of this type does that.</summary>
    internal FakeFolder AddSpecial(int folderId, string name, int defaultItemType = 0, FakeFolder? under = null, string? entryId = null)
    {
        FakeFolder folder = AddPlain(name, defaultItemType, under, entryId);
        _special[folderId] = folder;
        if (folderId == ArchiveFolderResolution.OlFolderArchive && ArchiveDesignatedInPersistData)
        {
            _persistData[SpecialFolders.ArchivePersistId] = folder.EntryId;
        }
        else if (SpecialFolders.ValidFolderBit(folderId) == null)
        {
            if (DesignatesOnTrueRoot && SpecialFolders.AdditionalRenIndex(folderId) == null)
            {
                _rootDesignations[folderId] = folder.EntryId;
            }

            if (!DesignatesOnTrueRoot || _special.ContainsKey(SpecialFolders.OlFolderInbox))
            {
                _inboxDesignations[folderId] = folder.EntryId;
            }
        }

        return folder;
    }

    /// <summary>The Inbox's PR_ADDITIONAL_REN_ENTRYIDS_EX, as Outlook builds it: blocks, element, sentinel.</summary>
    private byte[] PersistDataBlob()
    {
        List<byte> blob = new List<byte>();
        foreach (KeyValuePair<int, string> block in _persistData)
        {
            byte[] entryId = Convert.FromHexString(block.Value);
            int size = 4 + entryId.Length;
            blob.AddRange(new[] { (byte)(block.Key & 0xFF), (byte)(block.Key >> 8), (byte)(size & 0xFF), (byte)(size >> 8) });
            blob.AddRange(new byte[] { 0x01, 0x00, (byte)(entryId.Length & 0xFF), (byte)(entryId.Length >> 8) });
            blob.AddRange(entryId);
        }

        blob.AddRange(new byte[] { 0, 0, 0, 0 });
        return blob.ToArray();
    }

    internal FakeFolder AddPlain(string name, int defaultItemType = 0, FakeFolder? under = null, string? entryId = null)
    {
        entryId ??= "0000000038A1BB1005E5101AA1BB08002B2A56C2" + (_nextId++).ToString("X8", System.Globalization.CultureInfo.InvariantCulture);
        FakeFolder folder = new FakeFolder(entryId, name, "\\\\" + _displayName + "\\" + name, defaultItemType, under ?? Root);
        _byEntryId[entryId] = folder;
        if (under == null)
        {
            _rootChildren.Add(entryId);
        }

        return folder;
    }

    /// <summary>Designates an entry id on the Inbox, also one that names no folder.</summary>
    internal void DesignateOnInbox(int folderId, string entryId)
    {
        _inboxDesignations[folderId] = entryId;
    }

    public PropertyRead ReadStoreProperty(string schemaName)
    {
        PropertyReads++;
        if (schemaName == SpecialFolders.ValidFolderMaskSchema)
        {
            if (MaskRead == PropertyReadStatus.NotFound)
            {
                return PropertyRead.Missing();
            }

            if (MaskRead == PropertyReadStatus.Failed)
            {
                return PropertyRead.Failure();
            }

            int mask = 0x01; // FOLDER_IPM_SUBTREE_VALID
            foreach (int id in new[] { 3, 4, 5, 6 })
            {
                if (_special.ContainsKey(id))
                {
                    mask |= SpecialFolders.ValidFolderBit(id)!.Value;
                }
            }

            return PropertyRead.Found(mask);
        }

        if (StoreDesignationFails)
        {
            return PropertyRead.Failure();
        }

        if (schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
            && DesignatedOnStore.Contains(ArchiveFolderResolution.OlFolderArchive)
            && _special.TryGetValue(ArchiveFolderResolution.OlFolderArchive, out FakeFolder? archive))
        {
            return PropertyRead.Found(Convert.FromHexString(archive.EntryId));
        }

        return PropertyRead.Missing();
    }

    public PropertyRead ReadRootFolderProperty(string schemaName)
    {
        PropertyReads++;
        if (!DesignatesOnTrueRoot || schemaName != SpecialFolders.ParentEntryIdSchema || TrueRootParentRead == PropertyReadStatus.NotFound)
        {
            return PropertyRead.Missing();
        }

        return TrueRootParentRead == PropertyReadStatus.Failed
            ? PropertyRead.Failure()
            : PropertyRead.Found(Convert.FromHexString(TrueRootEntryId));
    }

    public PropertyRead ReadFolderProperty(object folder, string schemaName)
    {
        PropertyReads++;
        if (_trueRoot != null && ReferenceEquals(folder, _trueRoot))
        {
            int? rootFolderId = schemaName == SpecialFolders.DraftsEntryIdSchema
                ? SpecialFolders.OlFolderDrafts
                : schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
                    ? ArchiveFolderResolution.OlFolderArchive
                    : null;
            return rootFolderId.HasValue && _rootDesignations.TryGetValue(rootFolderId.Value, out string? onRoot)
                ? PropertyRead.Found(Convert.FromHexString(onRoot))
                : PropertyRead.Missing();
        }

        if (!_special.TryGetValue(SpecialFolders.OlFolderInbox, out FakeFolder? inbox) || !ReferenceEquals(folder, inbox))
        {
            return PropertyRead.Missing();
        }

        if (InboxDesignationRead != PropertyReadStatus.Found)
        {
            return InboxDesignationRead == PropertyReadStatus.NotFound ? PropertyRead.Missing() : PropertyRead.Failure();
        }

        if (schemaName == SpecialFolders.AdditionalRenEntryIdsSchema)
        {
            bool any = false;
            object[] slots = new object[6];
            for (int index = 0; index < 5; index++)
            {
                if (_inboxDesignations.TryGetValue(19 + index, out string? entryId))
                {
                    slots[index] = Convert.FromHexString(entryId);
                    any = true;
                }
                else
                {
                    slots[index] = Array.Empty<byte>();
                }
            }

            slots[5] = new byte[] { 0, 0, 0, 0 };
            return any ? PropertyRead.Found(slots) : PropertyRead.Missing();
        }

        if (schemaName == SpecialFolders.AdditionalRenEntryIdsExSchema)
        {
            return _persistData.Count > 0 ? PropertyRead.Found(PersistDataBlob()) : PropertyRead.Missing();
        }

        int? folderId = schemaName == SpecialFolders.DraftsEntryIdSchema
            ? SpecialFolders.OlFolderDrafts
            : schemaName == ArchiveFolderResolution.ArchiveEntryIdPropertySchema
                ? ArchiveFolderResolution.OlFolderArchive
                : null;
        return folderId.HasValue && _inboxDesignations.TryGetValue(folderId.Value, out string? designated)
            ? PropertyRead.Found(Convert.FromHexString(designated))
            : PropertyRead.Missing();
    }

    public object? GetDefaultFolder(int olDefaultFolderId)
    {
        GetDefaultFolderCalls.Add(olDefaultFolderId);
        if (DefaultFolderCallFails.Contains(olDefaultFolderId))
        {
            throw new COMException("The operation failed.", unchecked((int)0x80004005));
        }

        if (olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive && ArchiveCallAnswersNull)
        {
            if (ArchiveCallAddsUnreturnedRootFolder)
            {
                AddPlain("Archive");
            }

            return null;
        }

        if (_special.TryGetValue(olDefaultFolderId, out FakeFolder? existing))
        {
            return existing;
        }

        // As Outlook: make the folder the store does not have, and designate it.
        int itemType = olDefaultFolderId == ArchiveFolderResolution.OlFolderArchive ? CreatedArchiveItemType : 0;
        FakeFolder made = AddSpecial(olDefaultFolderId, NameOfSpecial(olDefaultFolderId), itemType);
        Created.Add(olDefaultFolderId);
        return made;
    }

    public PropertyReadStatus OpenFolder(string entryIdHex, out object? folder)
    {
        if (DesignatesOnTrueRoot && string.Equals(entryIdHex, TrueRootEntryId, StringComparison.OrdinalIgnoreCase))
        {
            // The true root is no folder a person sees: it is not listed, counted or walked.
            _trueRoot ??= new FakeFolder(TrueRootEntryId, string.Empty, "\\\\" + _displayName, 0);
            folder = _trueRoot;
            return PropertyReadStatus.Found;
        }

        if (_byEntryId.TryGetValue(entryIdHex, out FakeFolder? found))
        {
            folder = found;
            return PropertyReadStatus.Found;
        }

        folder = null;
        return PropertyReadStatus.NotFound;
    }

    public IReadOnlyList<string>? ListRootChildEntryIds()
    {
        RootListings++;
        return RootListingFails || (LaterRootListingsFail && RootListings > 1) ? null : _rootChildren.ToList();
    }

    private static string NameOfSpecial(int olDefaultFolderId)
    {
        return olDefaultFolderId switch
        {
            ArchiveFolderResolution.OlFolderArchive => "Archive",
            SpecialFolders.OlFolderJunk => "Junk Email",
            SpecialFolders.OlFolderDrafts => "Drafts",
            SpecialFolders.OlFolderDeletedItems => "Deleted Items",
            _ => "Special " + olDefaultFolderId.ToString(System.Globalization.CultureInfo.InvariantCulture),
        };
    }

    public string? EntryIdOf(object folder)
    {
        string? entryId = (folder as FakeFolder)?.EntryId;
        return entryId == null || EntryIdUnreadable.Contains(entryId) ? null : entryId;
    }

    public SpecialFolderFacts Describe(object folder)
    {
        FakeFolder f = (FakeFolder)folder;
        return new SpecialFolderFacts(f.EntryId, f.Name, f.FolderPath, StoreId, f.DefaultItemType);
    }

    public void Release(object? comObject)
    {
        if (comObject != null)
        {
            Released.Add(comObject);
        }
    }

    /// <summary>Holds that no lookup made a folder in the store.</summary>
    internal static void AssertCreatedNothing(FakeStore store)
    {
        Assert.True(
            store.Created.Count == 0,
            "a lookup that only reads made folder(s) " + string.Join(", ", store.Created) + " in the store");
    }
}

/// <summary>One folder of a <see cref="FakeStore"/>.</summary>
internal sealed class FakeFolder
{
    internal FakeFolder(string entryId, string name, string folderPath, int defaultItemType, FakeFolder? above = null)
    {
        Above = above;
        EntryId = entryId;
        Name = name;
        FolderPath = folderPath;
        DefaultItemType = defaultItemType;
    }

    internal string EntryId { get; }

    internal string Name { get; }

    internal string FolderPath { get; }

    internal int DefaultItemType { get; }

    /// <summary>The folder it stands in; null for the store's top folder.</summary>
    internal FakeFolder? Above { get; }
}

/// <summary>What can go wrong on the way up from a folder two levels under another one.</summary>
public enum BrokenOnTheWayUp
{
    /// <summary>The folder above gives no parent.</summary>
    Parent,

    /// <summary>The folder above gives no EntryID.</summary>
    EntryId,

    /// <summary>The store's top folder is not known, so nothing says that the walk came to the end.</summary>
    Top,
}
