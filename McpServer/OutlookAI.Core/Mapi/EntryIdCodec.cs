// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// The entry ids in the addresses of the search index. Each byte <c>b</c> of an id stands there as the character <c>b +
    /// 0xAC00</c>, which Microsoft documents.
    /// <para>
    /// A mail's entry id in a data file has 24 bytes: 4 flag bytes that are zero, the store's UID of 16 bytes, and a node id of
    /// 4. In an address the first byte can be 0xEF: it is in Microsoft's example, and with Office LTSC 2024 it was 0. So the flag
    /// bytes are put back as zeros before <c>Namespace.GetItemFromID</c> gets the id.
    /// </para>
    /// </summary>
    public static class EntryIdCodec
    {
        /// <summary>What is added to each byte.</summary>
        public const int EncodingOffset = 0xAC00;

        /// <summary>The length in bytes of a mail's entry id in a data file.</summary>
        public const int MessageEntryIdLength = 24;

        /// <summary>The bytes as an address spells them.</summary>
        public static string EncodeBytes(byte[] bytes)
        {
            if (bytes == null)
            {
                throw new ArgumentNullException(nameof(bytes));
            }

            StringBuilder sb = new StringBuilder(bytes.Length);
            foreach (byte b in bytes)
            {
                sb.Append((char)(EncodingOffset + b));
            }

            return sb.ToString();
        }

        /// <summary>The bytes that a part of an address spells. False when it has a character that stands for no byte.</summary>
        public static bool TryDecodeEncodedBytes(string? encoded, out byte[] bytes)
        {
            bytes = Array.Empty<byte>();
            if (string.IsNullOrEmpty(encoded))
            {
                return false;
            }

            byte[] result = new byte[encoded!.Length];
            for (int i = 0; i < encoded.Length; i++)
            {
                int value = encoded[i] - EncodingOffset;
                if (value < 0 || value > 0xFF)
                {
                    return false;
                }

                result[i] = (byte)value;
            }

            bytes = result;
            return true;
        }

        /// <summary>
        /// The entry id that the last part of a mail's address spells, in the form that opens the mail. False when it has not 24
        /// bytes.
        /// </summary>
        public static bool TryDecodeMessageEntryId(string? encodedTail, out DecodedEntryId? decoded)
        {
            decoded = null;
            if (!TryDecodeEncodedBytes(encodedTail, out byte[] bytes) || bytes.Length != MessageEntryIdLength)
            {
                return false;
            }

            byte rawFirstByte = bytes[0];
            string storeUidHex = Hex.Upper(bytes, 4, 16);
            string nidHex = Hex.Upper(bytes, 20, 4);
            int nidLowFiveBits = bytes[20] & 0x1F;

            // An address can have 0xEF in front, and the flag bytes of an id in a data file are zero.
            string entryIdHex = "00000000" + storeUidHex + nidHex;

            decoded = new DecodedEntryId(entryIdHex, storeUidHex, nidHex, nidLowFiveBits, rawFirstByte);
            return true;
        }

        /// <summary>
        /// The other way round: the last part of the address by which Windows Search is asked for a mail, from the mail's entry
        /// id. False for an id of another length. The whole id goes in, its zeros in front, as Windows Search writes it in its
        /// own log. An index can have another first byte, so addresses are never compared as a whole but by their ids
        /// (<see cref="TryDecodeMessageEntryId"/>).
        /// </summary>
        public static bool TryEncodeMessageEntryId(string? entryIdHex, out string? encodedTail)
        {
            encodedTail = null;
            if (!Hex.TryDecode(entryIdHex, out byte[] bytes) || bytes.Length != MessageEntryIdLength)
            {
                return false;
            }

            encodedTail = EncodeBytes(bytes);
            return true;
        }

        /// <summary>An attachment's id: what stands between <c>/at=</c> and <c>:</c> in its address. Its length varies.</summary>
        public static bool TryDecodeAttachmentId(string? encodedAttachmentId, out byte[] bytes)
        {
            return TryDecodeEncodedBytes(encodedAttachmentId, out bytes);
        }
    }

    /// <summary>A mail's entry id, read from an address.</summary>
    public sealed class DecodedEntryId
    {
        internal DecodedEntryId(string entryIdHex, string storeUidHex, string nidHex, int nidLowFiveBits, byte rawFirstByte)
        {
            EntryIdHex = entryIdHex;
            StoreUidHex = storeUidHex;
            NidHex = nidHex;
            NidLowFiveBits = nidLowFiveBits;
            RawFirstByte = rawFirstByte;
        }

        /// <summary>48 hex digits, the flag bytes as zeros: what <c>Namespace.GetItemFromID</c> takes.</summary>
        public string EntryIdHex { get; }

        /// <summary>Bytes 4 to 19 in hex: the same for every item of a store.</summary>
        public string StoreUidHex { get; }

        /// <summary>Bytes 20 to 23 in hex: the node id, its lowest byte first.</summary>
        public string NidHex { get; }

        /// <summary>
        /// The lowest five bits of the node id, which say what it is of: 4 is a mail ([MS-PST], NID_TYPE_NORMAL_MESSAGE).
        /// </summary>
        public int NidLowFiveBits { get; }

        /// <summary>The first byte as the address has it.</summary>
        public byte RawFirstByte { get; }
    }
}
