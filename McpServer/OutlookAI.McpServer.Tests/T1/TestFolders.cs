// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Synthetic folder and store IDs for T1 stand-in sessions (Q131-Q136): every store name gets a
/// deterministic PST-format root folder entry id - four zero flag bytes, a 16-byte provider UID drawn
/// from the name, node id 0x8022 - and every folder path in it a deterministic folder entry id with
/// its own node id. A stand-in answers <c>TryDescribeFolder</c> for any ID made here
/// (<see cref="Describe"/>), so a test addresses a folder exactly as an agent does: by its ID. Every
/// id is synthetic - live ids never enter the repository.
/// </summary>
internal static class TestFolders
{
    private static readonly ConcurrentDictionary<string, (string Store, string[] Names)> Known =
        new(OutlookIds.OneFolder);

    /// <summary>The 16-byte provider UID of a store name.</summary>
    internal static byte[] Uid(string store)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("store:" + store));
        return hash.Take(16).ToArray();
    }

    /// <summary>
    /// A PST store's EntryID: the store provider's header (msspst.dll) and then the file's path in
    /// UTF-16, with its terminator.
    /// </summary>
    internal static byte[] PstStoreEntryId(string path)
    {
        byte[] header = Convert.FromHexString(
            "0000000038A1BB1005E5101AA1BB08002B2A56C200006D737073742E646C6C00000000004E495441F9BFB80100AA0037D96E0000" + "0000");
        return header.Concat(Encoding.Unicode.GetBytes(path + "\0")).ToArray();
    }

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
    /// A folder's entry id (hex) by its NAMES from the store's top down, for a folder a joined path
    /// cannot say: a name that holds '/' (Outlook allows one - runbook section 8 item 26) or begins or
    /// ends with a space. Its node id is drawn from the names, apart from every path-made one.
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
    /// The detail, given the root folder entry id of its store - the one it was made with, when it was made
    /// with one (two stores of one name are told apart that way), else one drawn from its display name.
    /// </summary>
    internal static ComStoreDetail WithRoot(ComStoreDetail d)
    {
        // A store that would not open (question 243) has no root to read: it keeps none, and keeps what it answered.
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
    /// <see cref="FolderEntryId"/> (its names: the path split on '/') or <see cref="FolderEntryIdOfNames"/>,
    /// a mail folder nothing refuses. Sets the out slot; <c>FolderNotFound</c> for an id it never made. The store's name is
    /// the one the ids were drawn from, or <paramref name="storeName"/>.
    /// </summary>
    internal static ComFolderDetail? Describe(
        object?[]? args, string? storeEntryId = null, bool? holdsMailToSend = false, string? storeName = null, string? refusedAsTarget = null)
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
            entryId, segments[^1], segments, storeName ?? folder.Store, storeEntryId, RootEntryId(folder.Store),
            defaultItemType: 0, itemCount: 1, unreadCount: 0, isStoreRoot: false, refusedAsTarget, holdsMailToSend: holdsMailToSend);
    }

    private static string EntryId(string store, uint nid)
    {
        byte[] id = new byte[24];
        Array.Copy(Uid(store), 0, id, 4, 16);
        BitConverter.GetBytes(nid).CopyTo(id, 20);
        return Convert.ToHexString(id);
    }
}
