// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text;
using OutlookAI.Core.Mapi;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>Which documented form a folder's entry id has, read from its bytes alone.</summary>
public enum FolderEntryIdKind
{
    /// <summary>Neither form below: a length or a fixed field does not fit.</summary>
    Unknown = 0,

    /// <summary>
    /// [MS-PST] 2.4.3.2 (Mapping between EntryID and NID), 24 bytes: four flag bytes, the 16-byte provider UID, which is the
    /// store's <c>PidTagRecordKey</c>, and the folder's 4-byte node id, little-endian. Every PST has it, and every OST that
    /// Outlook keeps in that format (IMAP, the older Outlook.com connector). Node ids are given out by counting up per type
    /// ([MS-PST] 2.2.2.6, <c>rgnid</c>), so a deleted folder's node id is not given out again.
    /// </summary>
    Pst = 1,

    /// <summary>
    /// [MS-OXCDATA] 2.2.4.1 (Folder EntryID), 46 bytes: four flag bytes, the 16-byte provider UID (a private mailbox's
    /// MailboxGuid), a 2-byte folder type, the folder's FID as a 16-byte database GUID and a 6-byte global counter, and two
    /// pad bytes. Exchange, cached or online.
    /// </summary>
    ExchangeFolder = 2,
}

/// <summary>
/// A folder's entry id taken apart as documented, so that <c>T2/LiveFolderIdentityTests</c> can say which part changes when
/// a folder is renamed, moved or made again. It only names the parts; whether an id is valid is for Outlook to say.
/// </summary>
public sealed class FolderEntryIdLayout
{
    /// <summary>[MS-PST] 2.2.2.1: a NID's low five bits are its type; 0x02 is NID_TYPE_NORMAL_FOLDER.</summary>
    public const int NidTypeNormalFolder = 0x02;

    /// <summary>[MS-PST] 2.2.2.1: NID_TYPE_SEARCH_FOLDER.</summary>
    public const int NidTypeSearchFolder = 0x03;

    /// <summary>[MS-PST] 2.2.2.1: NID_TYPE_NORMAL_MESSAGE.</summary>
    public const int NidTypeNormalMessage = 0x04;

    /// <summary>[MS-OXCDATA] 2.2.4: eitLTPrivateFolder, the folder type of every folder in a private mailbox.</summary>
    public const int ExchangePrivateFolderType = 0x0001;

    /// <summary>[MS-OXCDATA] 2.2.4: eitLTPublicFolder.</summary>
    public const int ExchangePublicFolderType = 0x0003;

    private FolderEntryIdLayout(byte[] bytes, FolderEntryIdKind kind)
    {
        Bytes = bytes;
        Kind = kind;
    }

    /// <summary>The id's bytes.</summary>
    public byte[] Bytes { get; }

    /// <summary>Which layout the bytes fit.</summary>
    public FolderEntryIdKind Kind { get; }

    /// <summary>Length in bytes.</summary>
    public int Length => Bytes.Length;

    /// <summary>The four flag bytes as hex: 00000000 for every long-term id.</summary>
    public string FlagsHex => Hex(0, Math.Min(4, Bytes.Length));

    /// <summary>
    /// Bytes 4 to 19 as hex: the provider UID. In a PST that is the store's record key, in Exchange the mailbox GUID. Null
    /// when the id is shorter than 20 bytes.
    /// </summary>
    public string? ProviderUidHex => Bytes.Length >= 20 ? Hex(4, 16) : null;

    /// <summary>The part that names the folder within its store: the NID in a PST, the FID (database GUID and global counter) in Exchange.</summary>
    public string? FolderPartHex => Kind switch
    {
        FolderEntryIdKind.Pst => Hex(20, 4),
        FolderEntryIdKind.ExchangeFolder => Hex(22, 22),
        _ => null,
    };

    /// <summary>The type in a PST id's node id (the low five bits of its first byte); null for any other form.</summary>
    public int? NidType => Kind == FolderEntryIdKind.Pst ? Bytes[20] & 0x1F : null;

    /// <summary>An Exchange id's folder type (little-endian, bytes 20 and 21); null for any other form.</summary>
    public int? ExchangeFolderType => Kind == FolderEntryIdKind.ExchangeFolder ? Bytes[20] | (Bytes[21] << 8) : null;

    /// <summary>A PST id's node id as a number (little-endian, bytes 20 to 23); null for any other form.</summary>
    public uint? Nid => Kind == FolderEntryIdKind.Pst ? BitConverter.ToUInt32(Bytes, 20) : null;

    /// <summary>
    /// What the Windows Search index has in <c>System.ProviderItemID</c> for what a PST id names: <c>N</c> and its node id
    /// in ten digits, as <c>N0000032898</c> for 0x8082. It is unique only within its store: the Inboxes of two PSTs share
    /// it. Null for any other form.
    /// </summary>
    public string? PstProviderItemId => Nid is uint nid ? ProviderItemIdOf(nid) : null;

    /// <summary>A node id as <c>System.ProviderItemID</c> spells it, by the product's own rule (<see cref="OutlookIds.ProviderItemIdOf"/>).</summary>
    public static string ProviderItemIdOf(uint nid)
    {
        return OutlookIds.ProviderItemIdOf(nid);
    }

    /// <summary>
    /// Reads an entry id from hex. Null for text that is no hex. Hex that fits neither form gives
    /// <see cref="FolderEntryIdKind.Unknown"/>, so that a caller can still report its length and flags.
    /// </summary>
    public static FolderEntryIdLayout? Parse(string? entryIdHex)
    {
        if (!OutlookAI.Core.AddIn.Hex.TryDecode(entryIdHex, out byte[] bytes) || bytes.Length == 0)
        {
            return null;
        }

        return new FolderEntryIdLayout(bytes, Classify(bytes));
    }

    /// <summary>
    /// Every way in which a row of the index could hold these bytes: hex in either letter case, base64, and the encoding
    /// that the index uses for an item's id in its address (<see cref="EntryIdCodec.EncodeBytes"/>, each byte added to
    /// U+AC00). A row that holds a folder's id in one of them could lead to the folder without Outlook.
    /// </summary>
    public static IReadOnlyList<string> Spellings(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        string hex = Convert.ToHexString(bytes);
        return new[]
        {
            hex,
            hex.ToLowerInvariant(),
            Convert.ToBase64String(bytes),
            EntryIdCodec.EncodeBytes(bytes),
        };
    }

    /// <summary>
    /// Whether a value from a row of the index holds <paramref name="needle"/>: a text in one of its
    /// <see cref="Spellings"/>, a byte array as the bytes themselves, an array element by element.
    /// </summary>
    public static bool ValueCarries(object? value, byte[] needle)
    {
        ArgumentNullException.ThrowIfNull(needle);
        if (value == null || needle.Length == 0)
        {
            return false;
        }

        if (value is byte[] blob)
        {
            return IndexOf(blob, needle) >= 0;
        }

        if (value is string text)
        {
            foreach (string spelling in Spellings(needle))
            {
                if (text.Contains(spelling, StringComparison.Ordinal))
                {
                    return true;
                }
            }

            return false;
        }

        if (value is System.Collections.IEnumerable many)
        {
            foreach (object? element in many)
            {
                if (ValueCarries(element, needle))
                {
                    return true;
                }
            }

            return false;
        }

        return ValueCarries(Convert.ToString(value, CultureInfo.InvariantCulture), needle);
    }

    /// <summary>Whether two hex entry ids are the same bytes, whatever their letter case.</summary>
    public static bool SameBytes(string? a, string? b)
    {
        return OutlookAI.Core.AddIn.Hex.TryDecode(a, out byte[] x)
            && OutlookAI.Core.AddIn.Hex.TryDecode(b, out byte[] y)
            && x.AsSpan().SequenceEqual(y);
    }

    /// <summary>One line that names the parts, for a test's output.</summary>
    public string Describe()
    {
        StringBuilder sb = new StringBuilder();
        sb.Append(Kind).Append(", ").Append(Length).Append(" bytes, flags ").Append(FlagsHex);
        switch (Kind)
        {
            case FolderEntryIdKind.Pst:
                sb.Append(", nid type 0x").Append(NidType!.Value.ToString("X2", CultureInfo.InvariantCulture));
                break;
            case FolderEntryIdKind.ExchangeFolder:
                sb.Append(", folder type 0x").Append(ExchangeFolderType!.Value.ToString("X4", CultureInfo.InvariantCulture));
                break;
        }

        return sb.ToString();
    }

    /// <summary>The form, by the rule the product uses for folder ids (<see cref="OutlookIds.Classify"/>).</summary>
    private static FolderEntryIdKind Classify(byte[] bytes)
    {
        return (FolderEntryIdKind)(int)OutlookIds.Classify(bytes);
    }

    private static int IndexOf(byte[] haystack, byte[] needle)
    {
        return haystack.AsSpan().IndexOf(needle);
    }

    private string Hex(int offset, int count)
    {
        return Convert.ToHexString(Bytes, offset, count);
    }
}
