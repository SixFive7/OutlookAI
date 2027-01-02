// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// The number behind a store's name in every index address: <c>mapi16://{SID}/StoreDisplayName($hash)/...</c>. Microsoft
    /// documents it (<i>Algorithm to Calculate the Store Hash Number</i>; the same code is MFCMAPI's <c>ComputeStoreHash</c>):
    /// <c>h = h * 33 + x</c> over the input's DWORDs, then over the bytes that are left, then for a public-folder store over the
    /// constant <c>'.PUB'</c>, then over the characters of a file path where there is one.
    /// <para>
    /// The input is the store's <c>PR_ENTRYID</c>, which is <c>Store.StoreID</c>, and for a cached Exchange store the
    /// <c>PR_MAPPING_SIGNATURE</c> in the profile. Office LTSC 2024 does so: the first with data files, the second with a cached
    /// mailbox of the user's own and one more beside it. Public folders were not tried.
    /// </para>
    /// <para>
    /// It has 32 bits, so it tells apart the few stores of one Windows user and not all there are:
    /// <see cref="OutlookAI.Core.IndexSearch.StoreIndexMatcher"/> takes no match that it finds twice.
    /// </para>
    /// </summary>
    public static class StoreHash
    {
        /// <summary>
        /// <c>'.PUB'</c> as a number: it makes the hash of a public-folder store differ from that of the mailbox with the same
        /// signature.
        /// </summary>
        public const uint PublicStoreConstant = 0x2E505542;

        /// <summary>
        /// Microsoft's <c>ComputeHash</c>. The characters of <paramref name="fileName"/> go in as UTF-16; Microsoft's code gives
        /// one only with a cached Exchange store's entry id.
        /// </summary>
        public static uint Compute(byte[] blob, bool publicStore = false, string? fileName = null)
        {
            if (blob == null)
            {
                throw new ArgumentNullException(nameof(blob));
            }

            uint hash = 0;
            int words = blob.Length / 4;
            for (int i = 0; i < words; i++)
            {
                uint dw = (uint)(blob[i * 4] | (blob[(i * 4) + 1] << 8) | (blob[(i * 4) + 2] << 16) | (blob[(i * 4) + 3] << 24));
                hash = unchecked((hash << 5) + hash + dw);
            }

            for (int i = words * 4; i < blob.Length; i++)
            {
                hash = unchecked((hash << 5) + hash + blob[i]);
            }

            if (publicStore)
            {
                hash = unchecked((hash << 5) + hash + PublicStoreConstant);
            }

            if (fileName != null)
            {
                foreach (char c in fileName)
                {
                    hash = unchecked((hash << 5) + hash + c);
                }
            }

            return hash;
        }

        /// <summary>
        /// The number in <c>($hash)</c>. Numbers are compared and not texts, because Outlook leaves out the zeros in front.
        /// </summary>
        public static bool TryParseUrlHash(string? digits, out uint value)
        {
            value = 0;
            if (string.IsNullOrEmpty(digits) || digits!.Length > 8)
            {
                return false;
            }

            return uint.TryParse(digits, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out value);
        }

        /// <summary>
        /// Every hash a store can have in the index, each with what it was made from. The index's own hash then tells which one
        /// Outlook used, so nothing has to be guessed from the store's type. What did not read is left out. One that by chance
        /// equals another store's is why <see cref="OutlookAI.Core.IndexSearch.StoreIndexMatcher"/> refuses a hash that two
        /// stores claim.
        /// </summary>
        public static IReadOnlyList<StoreHashCandidate> Candidates(
            string? storeIdHex,
            bool exchangeStore,
            bool publicStore,
            string? mappingSignatureHex,
            string? profileMappingSignatureHex,
            string? offlineStorePath)
        {
            var list = new List<StoreHashCandidate>(4);
            bool haveEntryId = Hex.TryDecode(storeIdHex, out byte[] entryId);
            if (haveEntryId)
            {
                list.Add(new StoreHashCandidate(StoreHashInput.EntryId, Compute(entryId)));
            }

            if (!exchangeStore)
            {
                return list;
            }

            if (Hex.TryDecode(profileMappingSignatureHex, out byte[] profileSignature))
            {
                list.Add(new StoreHashCandidate(StoreHashInput.ProfileMappingSignature, Compute(profileSignature, publicStore)));
            }

            if (Hex.TryDecode(mappingSignatureHex, out byte[] signature))
            {
                list.Add(new StoreHashCandidate(StoreHashInput.MappingSignature, Compute(signature, publicStore)));
            }

            if (haveEntryId && !string.IsNullOrEmpty(offlineStorePath))
            {
                list.Add(new StoreHashCandidate(StoreHashInput.EntryIdAndPath, Compute(entryId, publicStore, offlineStorePath)));
            }

            return list;
        }
    }

    /// <summary>What a <see cref="StoreHashCandidate"/> was made from.</summary>
    public enum StoreHashInput
    {
        /// <summary><c>Store.StoreID</c>: for every store that is not in Exchange.</summary>
        EntryId = 0,

        /// <summary>A cached Exchange store's <c>PR_MAPPING_SIGNATURE</c>, from its section of the profile.</summary>
        ProfileMappingSignature = 1,

        /// <summary>The same, from the store itself.</summary>
        MappingSignature = 2,

        /// <summary>
        /// <c>Store.StoreID</c> with the path of the .ost, which Microsoft documents as well for a cached Exchange store.
        /// </summary>
        EntryIdAndPath = 3,
    }

    /// <summary>A hash that a store can have in its index addresses.</summary>
    public sealed class StoreHashCandidate
    {
        public StoreHashCandidate(StoreHashInput input, uint hash)
        {
            Input = input;
            Hash = hash;
        }

        public StoreHashInput Input { get; }

        public uint Hash { get; }
    }
}
