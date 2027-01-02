// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// Which of the documented forms a folder's entry id has, told from its bytes. It says which bytes a folder ID can leave out.
    /// </summary>
    public enum FolderIdLayout
    {
        /// <summary>Neither of the two below: every byte is kept.</summary>
        Raw = 0,

        /// <summary>
        /// A data file's ([MS-PST] 2.4.3.2), 24 bytes: four zero flag bytes, the provider UID of 16, which is the store's record
        /// key, and the folder's node id of 4, its lowest byte first. So is that of every .ost that Outlook keeps in this format
        /// (IMAP, Outlook.com).
        /// </summary>
        Pst = 1,

        /// <summary>
        /// Exchange's ([MS-OXCDATA] 2.2.4.1), 46 bytes: four zero flag bytes, the provider UID of 16, which is the mailbox's
        /// GUID, a folder type of 2, the folder's id of 22 (the database's GUID and a counter), and two zero bytes.
        /// </summary>
        Exchange = 2,
    }

    /// <summary>What a store ID stands for (<see cref="OutlookIds.TryDecodeStoreId"/>).</summary>
    public sealed class StoreIdParts
    {
        internal StoreIdParts(string id, string? providerUidHex, string? storeEntryIdHex)
        {
            Id = id;
            ProviderUidHex = providerUidHex;
            StoreEntryIdHex = storeEntryIdHex;
        }

        /// <summary>The ID as this server writes it.</summary>
        public string Id { get; }

        /// <summary>
        /// The provider UID that every entry id in the store has at bytes 4 to 19, as hex: a data file's record key, an Exchange
        /// mailbox's GUID. Null for a store ID made from the store's own entry id.
        /// </summary>
        public string? ProviderUidHex { get; }

        /// <summary>The store's own entry id (<c>Store.StoreID</c>) as hex, when the ID holds it; else null.</summary>
        public string? StoreEntryIdHex { get; }
    }

    /// <summary>
    /// The IDs by which every tool names a folder or a store. Names are only shown.
    /// <para>
    /// A folder ID is the folder's own entry id (<c>Folder.EntryID</c>), written shorter and with a check character. Nothing has
    /// to be kept beside it: any tool opens the folder from it (<c>NameSpace.GetFolderFromID</c>), and the search index can be
    /// asked for the folder while Outlook is closed. In a data file the entry id stays the same when the folder is renamed, moved
    /// within the file or deleted to Deleted Items and after a restart, and no other folder gets it
    /// (<c>Docs/live-tier-on-the-vm.md</c> section 8 item 31).
    /// </para>
    /// <para>
    /// It is written as one letter for its kind, its bytes in Crockford's base32 (the digits and the capitals without I, L, O and
    /// U, the highest bit first), and one check character. The kinds:
    /// </para>
    /// <list type="table">
    /// <item><term><c>P</c></term><description>a folder of a data file (<see cref="FolderIdLayout.Pst"/>): 20 bytes, without the
    /// four zero flag bytes; 34 characters.</description></item>
    /// <item><term><c>X</c></term><description>a folder in Exchange (<see cref="FolderIdLayout.Exchange"/>): 40 bytes, without
    /// the zeros in front and behind; 66 characters.</description></item>
    /// <item><term><c>R</c></term><description>any other folder, with every byte.</description></item>
    /// <item><term><c>S</c></term><description>a store: the provider UID of 16 bytes that every entry id in it has; 28
    /// characters. So a folder ID also tells its store (<see cref="StoreIdOfEntryId"/>).</description></item>
    /// <item><term><c>T</c></term><description>a store whose top folder did not read or has no provider UID: its own entry id
    /// (<c>Store.StoreID</c>), with every byte.</description></item>
    /// </list>
    /// <para>
    /// The check character is the polynomial check over GF(32) with generator <c>x</c> and modulus <c>x^5 + x^2 + 1</c>, which is
    /// primitive: every character before it, the kind too, is a coefficient, and with the check the whole comes to zero. Any one
    /// wrong character, and any two swapped that stand fewer than 31 places apart, change that, so a mistyped ID is refused and
    /// not taken for another folder. The fixed lengths of P, X and S show a character too few or too many.
    /// </para>
    /// <para>
    /// When an ID is read back, small letters are as good as capitals, <c>I</c> and <c>L</c> count as <c>1</c> and <c>O</c> as
    /// <c>0</c>, and hyphens are ignored. Anything that is no ID, as a name, a path or an entry id in hex, is refused with the
    /// way to <c>find_folder</c> (<see cref="DescribeFolderIdProblem"/>).
    /// </para>
    /// </summary>
    public static class OutlookIds
    {
        /// <summary>Crockford's base32: the digits, then the letters without I, L, O and U.</summary>
        public const string Alphabet = "0123456789ABCDEFGHJKMNPQRSTVWXYZ";

        public const char PstFolderKind = 'P';

        public const char ExchangeFolderKind = 'X';

        public const char RawFolderKind = 'R';

        public const char StoreUidKind = 'S';

        public const char RawStoreKind = 'T';

        public const int ProviderUidLength = 16;

        /// <summary>The kind, 32 characters and the check.</summary>
        public const int PstFolderIdLength = 34;

        /// <summary>The kind, 64 characters and the check.</summary>
        public const int ExchangeFolderIdLength = 66;

        /// <summary>The kind, 26 characters and the check.</summary>
        public const int StoreUidIdLength = 28;

        private const int PstEntryIdLength = 24;

        private const int ExchangeEntryIdLength = 46;

        /// <summary>The longest entry id an ID can hold. A store's has a few hundred bytes.</summary>
        private const int MaxEntryIdBytes = 4096;

        /// <summary>
        /// The shortest entry id an R or T ID can hold: four flag bytes and a provider UID are 20 bytes. What is shorter is a
        /// word that begins with R or T and happens to pass the check.
        /// </summary>
        private const int MinRawEntryIdBytes = 20;

        /// <summary>From this length on, what is refused is taken for a mistyped ID and not for a name.</summary>
        private const int MinIdLookingLength = 20;

        // x^5 + x^2 + 1 as a bit mask, the modulus of the check's field.
        private const int FieldModulus = 0x25;

        /// <summary>Which form the bytes of an entry id have.</summary>
        public static FolderIdLayout Classify(byte[] entryId)
        {
            if (entryId == null)
            {
                throw new ArgumentNullException(nameof(entryId));
            }

            bool zeroFlags = entryId.Length >= 4 && entryId[0] == 0 && entryId[1] == 0 && entryId[2] == 0 && entryId[3] == 0;
            if (!zeroFlags)
            {
                return FolderIdLayout.Raw;
            }

            if (entryId.Length == PstEntryIdLength)
            {
                return FolderIdLayout.Pst;
            }

            if (entryId.Length == ExchangeEntryIdLength && entryId[44] == 0 && entryId[45] == 0)
            {
                return FolderIdLayout.Exchange;
            }

            return FolderIdLayout.Raw;
        }

        /// <summary>
        /// A folder's entry id in the form that lasts, for one in the form that the copy of a shared mailbox on this PC gives;
        /// any other comes back as it is. That form has 0x80 in the second of the two bytes that say of what kind the id is, and
        /// a number in the last two. Outlook hands over the one or the other by the way in which it first opened the folder, and
        /// opens the folder by either.
        /// </summary>
        internal static string? LastingFolderId(string? entryIdHex)
        {
            const int Kind = 40;
            return entryIdHex is { Length: 2 * ExchangeEntryIdLength } id && id.StartsWith("00000000", StringComparison.Ordinal)
                    && id[Kind] == '0' && id[Kind + 1] is '0' or '1' or '2' && id[Kind + 2] == '8' && id[Kind + 3] == '0'
                ? id.Substring(0, Kind) + "0100" + id.Substring(Kind + 4, 44) + "0000"
                : entryIdHex;
        }

        /// <summary>
        /// What tells the folder with this entry id from every other on its server, as hex: the 22 bytes of its PR_SOURCE_KEY,
        /// which stand in every form of the id. Null for an id of another kind.
        /// </summary>
        internal static string? FolderKeyOf(byte[]? entryId) => entryId?.Length == ExchangeEntryIdLength ? Hex.Upper(entryId).Substring(44, 44) : null;

        /// <summary>Whether two entry ids name one folder, whichever form each came in (<see cref="LastingFolderId"/>).</summary>
        internal static IEqualityComparer<string?> OneFolder { get; } = new FolderComparer();

        private sealed class FolderComparer : IEqualityComparer<string?>
        {
            public bool Equals(string? x, string? y) => StringComparer.OrdinalIgnoreCase.Equals(LastingFolderId(x), LastingFolderId(y));

            public int GetHashCode(string? obj) => obj == null ? 0 : StringComparer.OrdinalIgnoreCase.GetHashCode(LastingFolderId(obj)!);
        }

        /// <summary>
        /// The folder ID for a folder's entry id in hex; null when it is not hex. The same one for every form of the id
        /// (<see cref="LastingFolderId"/>), so that an AI that compares two answers sees one folder.
        /// </summary>
        public static string? FolderIdFromEntryId(string? entryIdHex)
        {
            return Hex.TryDecode(LastingFolderId(entryIdHex), out byte[] bytes) && bytes.Length > 0 && bytes.Length <= MaxEntryIdBytes
                ? FolderIdFromEntryId(bytes)
                : null;
        }

        public static string FolderIdFromEntryId(byte[] entryId)
        {
            if (entryId == null)
            {
                throw new ArgumentNullException(nameof(entryId));
            }

            switch (Classify(entryId))
            {
                case FolderIdLayout.Pst:
                    return Compose(PstFolderKind, Slice(entryId, 4, 20));
                case FolderIdLayout.Exchange:
                    return Compose(ExchangeFolderKind, Slice(entryId, 4, 40));
                default:
                    return Compose(RawFolderKind, entryId);
            }
        }

        /// <summary>
        /// The ID of the store that this entry id belongs to, a folder's or an item's: <c>S</c> and its provider UID. Null when
        /// it has none (<see cref="ProviderUidHexOf"/>).
        /// </summary>
        public static string? StoreIdOfEntryId(string? entryIdHex)
        {
            string? uid = ProviderUidHexOf(entryIdHex);
            return uid == null ? null : StoreIdFromProviderUid(uid);
        }

        /// <summary>
        /// A store's ID from what Outlook gives of it: <c>S</c> with the provider UID in its top folder's entry id, else <c>T</c>
        /// with its own entry id. Null when neither is hex.
        /// </summary>
        public static string? StoreIdOf(string? rootFolderEntryIdHex, string? storeEntryIdHex)
        {
            string? byUid = StoreIdOfEntryId(rootFolderEntryIdHex);
            if (byUid != null)
            {
                return byUid;
            }

            return Hex.TryDecode(storeEntryIdHex, out byte[] bytes) && bytes.Length > 0 && bytes.Length <= MaxEntryIdBytes
                ? Compose(RawStoreKind, bytes)
                : null;
        }

        /// <summary>The store ID for a provider UID of 32 hex digits.</summary>
        public static string StoreIdFromProviderUid(string providerUidHex)
        {
            if (!Hex.TryDecode(providerUidHex, out byte[] uid) || uid.Length != ProviderUidLength)
            {
                throw new ArgumentException("A provider UID is 16 bytes of hex.", nameof(providerUidHex));
            }

            return Compose(StoreUidKind, uid);
        }

        /// <summary>
        /// Bytes 4 to 19 of an entry id as hex: the provider UID, which says to which store it belongs. Null when the value is
        /// not hex, has fewer than 20 bytes, or has only zeros there.
        /// </summary>
        public static string? ProviderUidHexOf(string? entryIdHex)
        {
            if (!Hex.TryDecode(entryIdHex, out byte[] bytes) || bytes.Length < 4 + ProviderUidLength)
            {
                return null;
            }

            bool allZero = true;
            for (int i = 4; i < 4 + ProviderUidLength; i++)
            {
                allZero &= bytes[i] == 0;
            }

            return allZero ? null : Hex.Upper(bytes, 4, ProviderUidLength);
        }

        /// <summary>
        /// What the search index has in <c>System.ProviderItemID</c> for a folder of a data file: <c>N</c> and its node id in ten
        /// digits, as <c>N0000032898</c> for 0x8082. It tells the folder only within its store. Null for an entry id of another
        /// form.
        /// </summary>
        public static string? PstProviderItemId(byte[] entryId)
        {
            if (entryId == null || Classify(entryId) != FolderIdLayout.Pst)
            {
                return null;
            }

            uint nid = (uint)(entryId[20] | (entryId[21] << 8) | (entryId[22] << 16) | (entryId[23] << 24));
            return ProviderItemIdOf(nid);
        }

        /// <summary>A node id as <c>System.ProviderItemID</c> spells it.</summary>
        public static string ProviderItemIdOf(uint nid)
        {
            return "N" + nid.ToString("D10", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// The entry id, in hex, of a folder ID. False for what is no folder ID, and <paramref name="problem"/> then says why
        /// (<see cref="DescribeFolderIdProblem"/>).
        /// </summary>
        public static bool TryDecodeFolderId(string? id, string parameterName, out string entryIdHex, out string? problem)
        {
            entryIdHex = string.Empty;
            if (!TryReadSymbols(id, out string canonical, out int[] values) || values.Length < 3)
            {
                problem = DescribeFolderIdProblem(parameterName, id);
                return false;
            }

            if (!CheckHolds(values))
            {
                problem = DescribeFolderIdProblem(parameterName, id);
                return false;
            }

            char kind = canonical[0];
            byte[]? payload = DecodePayload(values);
            byte[]? entryId = null;
            if (payload != null)
            {
                switch (kind)
                {
                    case PstFolderKind when canonical.Length == PstFolderIdLength && payload.Length == 20:
                        entryId = new byte[PstEntryIdLength];
                        Array.Copy(payload, 0, entryId, 4, 20);
                        break;
                    case ExchangeFolderKind when canonical.Length == ExchangeFolderIdLength && payload.Length == 40:
                        entryId = new byte[ExchangeEntryIdLength];
                        Array.Copy(payload, 0, entryId, 4, 40);
                        break;
                    case RawFolderKind when payload.Length >= MinRawEntryIdBytes && payload.Length <= MaxEntryIdBytes:
                        entryId = payload;
                        break;
                }
            }

            if (entryId == null)
            {
                problem = DescribeFolderIdProblem(parameterName, id);
                return false;
            }

            entryIdHex = Hex.Upper(entryId);
            problem = null;
            return true;
        }

        /// <summary>
        /// What a store ID stands for. False for what is no store ID, and <paramref name="problem"/> then says why
        /// (<see cref="DescribeStoreIdProblem"/>).
        /// </summary>
        public static bool TryDecodeStoreId(string? id, string parameterName, out StoreIdParts? parts, out string? problem)
        {
            parts = null;
            if (!TryReadSymbols(id, out string canonical, out int[] values) || values.Length < 3 || !CheckHolds(values))
            {
                problem = DescribeStoreIdProblem(parameterName, id);
                return false;
            }

            byte[]? payload = DecodePayload(values);
            if (payload != null && canonical[0] == StoreUidKind && canonical.Length == StoreUidIdLength && payload.Length == ProviderUidLength)
            {
                parts = new StoreIdParts(canonical, Hex.Upper(payload), null);
            }
            else if (payload != null && canonical[0] == RawStoreKind && payload.Length >= MinRawEntryIdBytes && payload.Length <= MaxEntryIdBytes)
            {
                parts = new StoreIdParts(canonical, null, Hex.Upper(payload));
            }

            if (parts == null)
            {
                problem = DescribeStoreIdProblem(parameterName, id);
                return false;
            }

            problem = null;
            return true;
        }

        /// <summary>
        /// An ID that was typed, as this server writes it, to compare it with one of its own: in capitals, without hyphens, the
        /// look-alikes put right. Null when it has a character no ID has.
        /// </summary>
        public static string? Canonical(string? id)
        {
            return TryReadSymbols(id, out string canonical, out _) ? canonical : null;
        }

        /// <summary>
        /// Why this is not a folder ID, in words that say what to do: a name or a path gets the way to <c>find_folder</c>, and a
        /// store ID, an entry id in hex and a mistyped ID each have a sentence of their own.
        /// </summary>
        public static string DescribeFolderIdProblem(string parameterName, string? input)
        {
            string shown = Shown(input);
            string pointer = "Folders are addressed by ID; names and paths are for display only. " + FindFolderPointer(input)
                + " Pass that folderId here.";
            if (string.IsNullOrWhiteSpace(input))
            {
                return "'" + parameterName + "' is empty. " + pointer;
            }

            if (LooksLikeHexEntryId(input!))
            {
                return "'" + parameterName + "' takes a folder ID, and " + shown + " is a raw Outlook entry id in hex, not one. "
                    + pointer;
            }

            if (LooksLikeAnId(input!) && TryReadSymbols(input, out string canonical, out int[] values))
            {
                if (!CheckHolds(values))
                {
                    return "'" + parameterName + "' " + shown + " is not a valid ID: its last character is a check "
                        + "character and it does not match the rest, so a character was mistyped, lost or swapped. Copy the "
                        + "folderId exactly as list_folders or find_folder returned it.";
                }

                if (canonical[0] == StoreUidKind || canonical[0] == RawStoreKind)
                {
                    return "'" + parameterName + "' takes a folder ID, and " + shown + " is a STORE ID (a whole mailbox or "
                        + "data file). Pass it as store_id where a tool takes one, or get the folder's own ID from "
                        + "find_folder or list_folders.";
                }

                if (canonical[0] == PstFolderKind || canonical[0] == ExchangeFolderKind || canonical[0] == RawFolderKind)
                {
                    return "'" + parameterName + "' " + shown + " is not a complete folder ID: it is too short or too long "
                        + "for its kind, so part of it was lost or added. Copy the folderId exactly as list_folders or "
                        + "find_folder returned it.";
                }
            }

            return "'" + parameterName + "' takes a folder ID, not a folder name or path, and " + shown + " is not one. "
                + pointer;
        }

        /// <summary>
        /// How to get a folder's ID by its name, for every answer that refuses a name or a path. Of a path, the last part is
        /// offered as the name.
        /// </summary>
        public static string FindFolderPointer(string? nameOrPath)
        {
            return "Call find_folder with the folder's name" + LeafHint(nameOrPath) + " to get its folderId, or "
                + "list_folders for the whole tree.";
        }

        /// <summary>Why this is not a store ID, in words that say what to do.</summary>
        public static string DescribeStoreIdProblem(string parameterName, string? input)
        {
            string shown = Shown(input);
            string pointer = "Stores are addressed by ID; display names are for reading only. list_accounts lists every "
                + "store with its storeId (list_folders and find_folder show it too) - pass that storeId here.";
            if (string.IsNullOrWhiteSpace(input))
            {
                return "'" + parameterName + "' is empty. " + pointer;
            }

            if (UnopenedMailbox.PlaceOf(input) != null)
            {
                return "'" + parameterName + "' " + shown + " stands for a mailbox that Outlook does not open, so nothing in it can be read or "
                    + "searched. Only " + SearchFixNames.Tool + " with fix=" + SearchFixNames.LeaveMailboxOut + " takes it.";
            }

            if (LooksLikeAnId(input!) && TryReadSymbols(input, out string canonical, out int[] values))
            {
                if (!CheckHolds(values))
                {
                    return "'" + parameterName + "' " + shown + " is not a valid ID: its last character is a check "
                        + "character and it does not match the rest, so a character was mistyped, lost or swapped. Copy the "
                        + "storeId exactly as list_accounts returned it.";
                }

                if (canonical[0] == PstFolderKind || canonical[0] == ExchangeFolderKind || canonical[0] == RawFolderKind)
                {
                    return "'" + parameterName + "' takes a store ID, and " + shown + " is a FOLDER ID. A folder ID already "
                        + "names its store: pass it as folder_id where the tool takes one, or take the storeId that "
                        + "list_folders or find_folder shows beside the folder.";
                }

                if (canonical[0] == StoreUidKind || canonical[0] == RawStoreKind)
                {
                    return "'" + parameterName + "' " + shown + " is not a complete store ID: it is too short or too long "
                        + "for its kind. Copy the storeId exactly as list_accounts returned it.";
                }
            }

            return "'" + parameterName + "' takes a store ID, not a store's name or address, and " + shown + " is not one. "
                + pointer;
        }

        /// <summary>The ID for a kind and its bytes, with its check character.</summary>
        private static string Compose(char kind, byte[] payload)
        {
            StringBuilder sb = new StringBuilder(2 + ((payload.Length * 8) + 4) / 5);
            sb.Append(kind);
            int buffer = 0;
            int bits = 0;
            foreach (byte b in payload)
            {
                buffer = (buffer << 8) | b;
                bits += 8;
                while (bits >= 5)
                {
                    bits -= 5;
                    sb.Append(Alphabet[(buffer >> bits) & 0x1F]);
                }

                buffer &= (1 << bits) - 1;
            }

            if (bits > 0)
            {
                sb.Append(Alphabet[(buffer << (5 - bits)) & 0x1F]);
            }

            int[] values = new int[sb.Length];
            for (int i = 0; i < sb.Length; i++)
            {
                values[i] = Alphabet.IndexOf(sb[i]);
            }

            sb.Append(Alphabet[CheckValue(values)]);
            return sb.ToString();
        }

        /// <summary>The check for a row of characters: with it behind them the whole comes to zero.</summary>
        internal static int CheckValue(IReadOnlyList<int> values)
        {
            int r = 0;
            foreach (int v in values)
            {
                r = TimesGenerator(r) ^ v;
            }

            return TimesGenerator(r);
        }

        /// <summary>Whether a whole ID, its check character last, evaluates to zero.</summary>
        private static bool CheckHolds(IReadOnlyList<int> values)
        {
            int r = 0;
            foreach (int v in values)
            {
                r = TimesGenerator(r) ^ v;
            }

            return r == 0;
        }

        /// <summary>Multiplies a field element by the generator x, modulo x^5 + x^2 + 1.</summary>
        private static int TimesGenerator(int value)
        {
            value <<= 1;
            if ((value & 0x20) != 0)
            {
                value ^= FieldModulus;
            }

            return value & 0x1F;
        }

        /// <summary>
        /// The characters of an ID as it was typed: without hyphens and the white space around it, in capitals, I and L as 1 and
        /// O as 0. False when it has any other character.
        /// </summary>
        private static bool TryReadSymbols(string? input, out string canonical, out int[] values)
        {
            canonical = string.Empty;
            values = Array.Empty<int>();
            if (input == null)
            {
                return false;
            }

            string trimmed = input.Trim();
            if (trimmed.Length == 0 || trimmed.Length > 2 + ((MaxEntryIdBytes * 8) + 4) / 5)
            {
                return false;
            }

            StringBuilder sb = new StringBuilder(trimmed.Length);
            List<int> read = new List<int>(trimmed.Length);
            foreach (char raw in trimmed)
            {
                if (raw == '-')
                {
                    continue;
                }

                char c = char.ToUpperInvariant(raw);
                if (c == 'I' || c == 'L')
                {
                    c = '1';
                }
                else if (c == 'O')
                {
                    c = '0';
                }

                int value = c < 128 ? Alphabet.IndexOf(c) : -1;
                if (value < 0)
                {
                    return false;
                }

                sb.Append(c);
                read.Add(value);
            }

            if (read.Count == 0)
            {
                return false;
            }

            canonical = sb.ToString();
            values = read.ToArray();
            return true;
        }

        /// <summary>
        /// The bytes between the kind and the check. Null when no whole number of bytes gives so many characters, or when the
        /// bits left over are not zero.
        /// </summary>
        private static byte[]? DecodePayload(int[] values)
        {
            int symbols = values.Length - 2;
            int byteCount = (symbols * 5) / 8;
            if (byteCount == 0 || ((byteCount * 8) + 4) / 5 != symbols)
            {
                return null;
            }

            byte[] bytes = new byte[byteCount];
            int buffer = 0;
            int bits = 0;
            int written = 0;
            for (int i = 1; i <= symbols; i++)
            {
                buffer = (buffer << 5) | values[i];
                bits += 5;
                if (bits >= 8)
                {
                    bits -= 8;
                    if (written < byteCount)
                    {
                        bytes[written++] = (byte)((buffer >> bits) & 0xFF);
                    }

                    buffer &= (1 << bits) - 1;
                }
            }

            return written == byteCount && buffer == 0 ? bytes : null;
        }

        /// <summary>
        /// Whether what is no ID was meant as one: it is long, in capitals, and begins with a kind. It is then refused as a
        /// mistyped ID. All else is a name or a path; "Inbox" too has only characters that an ID can have.
        /// </summary>
        private static bool LooksLikeAnId(string input)
        {
            string trimmed = input.Trim();
            if (trimmed.Length < MinIdLookingLength || "PXRST".IndexOf(trimmed[0]) < 0)
            {
                return false;
            }

            foreach (char c in trimmed)
            {
                if (c != '-' && Alphabet.IndexOf(c) < 0)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool LooksLikeHexEntryId(string input)
        {
            string trimmed = input.Trim();
            return trimmed.Length >= 40 && (trimmed.Length % 2) == 0 && Hex.IsAllDigits(trimmed);
        }

        /// <summary>What was given, in quotes, and cut so that a long text does not fill the answer.</summary>
        private static string Shown(string? input)
        {
            if (input == null)
            {
                return "(nothing)";
            }

            string trimmed = input.Trim();
            return "'" + (trimmed.Length <= 80 ? trimmed : TextCut.Start(trimmed, 77) + "...") + "'";
        }

        /// <summary>
        /// The name to ask <c>find_folder</c> for, as an example in the sentence: the last part of what looks like a path. Empty
        /// when there is none to offer.
        /// </summary>
        private static string LeafHint(string? input)
        {
            if (string.IsNullOrWhiteSpace(input) || LooksLikeHexEntryId(input!))
            {
                return string.Empty;
            }

            string trimmed = input!.Trim().TrimEnd('/', '\\');
            int cut = Math.Max(trimmed.LastIndexOf('/'), trimmed.LastIndexOf('\\'));
            string leaf = cut >= 0 ? trimmed.Substring(cut + 1) : trimmed;
            if (leaf.Length == 0 || leaf.Length > 80)
            {
                return string.Empty;
            }

            return " (for example name: \"" + leaf + "\")";
        }

        private static byte[] Slice(byte[] source, int offset, int count)
        {
            byte[] slice = new byte[count];
            Array.Copy(source, offset, slice, 0, count);
            return slice;
        }
    }
}
