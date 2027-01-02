// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Concurrent;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Made-up ids of stores and folders for the stand-in sessions, always the same for the same name. A store's root
/// folder has an id as in a PST: four zero bytes, 16 bytes of the provider drawn from the store's name, and the number
/// 0x8022. Every folder in it has a number of its own. A stand-in answers <c>TryDescribeFolder</c> for every id made
/// here (<see cref="Describe"/>), so that a test names a folder as an AI does: by its id. No id of a real mailbox
/// stands here.
/// </summary>
internal static class TestFolders
{
    private static readonly ConcurrentDictionary<string, (string Store, string[] Names)> Known =
        new(OutlookIds.OneFolder);

    /// <summary>The 16 bytes of the provider, from a store's name.</summary>
    internal static byte[] Uid(string store)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("store:" + store));
        return hash.Take(16).ToArray();
    }

    /// <summary>
    /// The EntryID of a PST store: the head of the provider (msspst.dll), and the file's path in UTF-16 with a zero at
    /// its end.
    /// </summary>
    internal static byte[] PstStoreEntryId(string path)
    {
        byte[] header = Convert.FromHexString(
            "0000000038A1BB1005E5101AA1BB08002B2A56C200006D737073742E646C6C00000000004E495441F9BFB80100AA0037D96E0000" + "0000");
        return header.Concat(Encoding.Unicode.GetBytes(path + "\0")).ToArray();
    }

    /// <summary>
    /// A PST as the store map gets it from Outlook: the name in the profile, no Exchange, the file, and the store's own name,
    /// which is its root folder's and the one in the index. The same name when none is given.
    /// </summary>
    internal static StoreIndexIdentity PstStore(string displayName, string path, string? ownName = null)
        => new(displayName, 3, StoreHash.Candidates(Convert.ToHexString(PstStoreEntryId(path)), false, false, null, null, null),
            filePath: path, ownName: ownName ?? displayName);

    /// <summary>What every address in the index of one person begins with.</summary>
    internal const string IndexOfOnePerson = "mapi16://{S-1-5-21-1-2-3-1000}/";

    /// <summary>A store in the index, as the listing of the index gives it: its own name and its hash.</summary>
    internal static StoreScopeInfo IndexRoot(string ownName, uint hash)
        => StoreScopeInfo.FromStorePrefix(IndexOfOnePerson + ownName + "($" + hash.ToString("x", CultureInfo.InvariantCulture) + ")")!;

    /// <summary>A store's root folder entry id (hex).</summary>
    internal static string RootEntryId(string store) => EntryId(store, 0x8022);

    /// <summary>A store's ID as the tools show it.</summary>
    internal static string StoreId(string store) => OutlookIds.StoreIdOfEntryId(RootEntryId(store))!;

    /// <summary>A folder's entry id (hex): its node id drawn from the path, folder type 0x02.</summary>
    internal static string FolderEntryId(string store, string path)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("folder:" + store + "|" + path));
        uint nid = ((BitConverter.ToUInt32(hash, 0) & 0x00FFFFE0u) | 0x02u) | 0x00010000u;
        string entryId = EntryId(store, nid);
        Known[entryId] = (store, path.Split('/'));
        return entryId;
    }

    /// <summary>
    /// The entry id (hex) of a folder of a shared mailbox, in the layout of Exchange and in the form that lasts, or in the one in which Outlook
    /// gives it as a rule (<see cref="OutlookIds.LastingFolderId"/>).
    /// </summary>
    internal static string SharedFolderEntryId(string store, string path, bool asOutlookGivesIt)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("folder:" + store + "|" + path));
        string entryId = "00000000" + Convert.ToHexString(Uid(store)) + (asOutlookGivesIt ? "0180" : "0100") + Convert.ToHexString(hash.Take(22).ToArray())
            + (asOutlookGivesIt ? "0200" : "0000");
        Known[entryId] = (store, path.Split('/'));
        return entryId;
    }

    /// <summary>A folder's ID as the tools show it.</summary>
    internal static string FolderId(string store, string path) => OutlookIds.FolderIdFromEntryId(FolderEntryId(store, path))!;

    /// <summary>
    /// The same by the folder's names from the top of the store down, for one that a path cannot say: a name with a '/'
    /// in it, which Outlook allows, or with a space at either end. It differs from every id made from a path.
    /// </summary>
    internal static string FolderEntryIdOfNames(string store, IReadOnlyList<string> names)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("folder-names:" + store + "|" + string.Join("\u001F", names)));
        uint nid = ((BitConverter.ToUInt32(hash, 0) & 0x00FFFFE0u) | 0x02u) | 0x00010000u;
        string entryId = EntryId(store, nid);
        Known[entryId] = (store, names.ToArray());
        return entryId;
    }

    /// <summary>A folder's ID by its names, as the tools show it.</summary>
    internal static string FolderIdOfNames(string store, params string[] names) =>
        OutlookIds.FolderIdFromEntryId(FolderEntryIdOfNames(store, names))!;

    /// <summary>
    /// The store with a root folder: the one it was made with, which tells two stores of one name apart, or one made
    /// from its name.
    /// </summary>
    internal static ComStoreDetail WithRoot(ComStoreDetail d)
    {
        // A store that does not open has no root to read, and keeps what it answered.
        return new ComStoreDetail(
            d.DisplayName, d.StoreId, d.ExchangeStoreType, d.IsCachedExchange, d.NameUnreadable, d.FilePath,
            d.MappingSignatureHex, d.ExchangeProfileSectionHex, d.OwnName,
            d.OpenFailure != null ? null : d.RootFolderEntryId ?? RootEntryId(d.DisplayName),
            d.OpenFailure, d.ProfilePosition);
    }

    /// <summary>Every detail given its root folder entry id.</summary>
    internal static IReadOnlyList<ComStoreDetail> WithRoots(IEnumerable<ComStoreDetail> details) => details.Select(WithRoot).ToList();

    /// <summary>
    /// A stand-in's answer to <c>TryDescribeFolder(folderEntryId, out error)</c> for a folder made by
    /// <see cref="FolderEntryId"/> or <see cref="FolderEntryIdOfNames"/>: a mail folder that nothing refuses. For any
    /// other id the error is <c>FolderNotFound</c>. The store has the name its ids were made from, or
    /// <paramref name="storeName"/>. With <paramref name="namesGiven"/> the way up stopped short, and only these names of it are known.
    /// </summary>
    internal static ComFolderDetail? Describe(
        object?[]? args, string? storeEntryId = null, bool? holdsMailToSend = false, string? storeName = null, string? refusedAsTarget = null,
        string[]? namesGiven = null)
    {
        string entryId = (args?[0] as string) ?? string.Empty;
        if (!Known.TryGetValue(entryId, out (string Store, string[] Names) folder))
        {
            if (args != null && args.Length > 1)
            {
                args[1] = "FolderNotFound";
            }

            return null;
        }

        if (args != null && args.Length > 1)
        {
            args[1] = null;
        }

        string[] segments = folder.Names;
        return new ComFolderDetail(
            entryId, segments[^1], namesGiven ?? segments, storeName ?? folder.Store, storeEntryId, RootEntryId(folder.Store),
            defaultItemType: 0, itemCount: 1, unreadCount: 0, isStoreRoot: false, refusedAsTarget, pathComplete: namesGiven == null,
            holdsMailToSend: holdsMailToSend);
    }

    private static string EntryId(string store, uint nid)
    {
        byte[] id = new byte[24];
        Array.Copy(Uid(store), 0, id, 4, 16);
        BitConverter.GetBytes(nid).CopyTo(id, 20);
        return Convert.ToHexString(id);
    }
}
