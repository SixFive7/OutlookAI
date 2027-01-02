// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Mapi
{
    /// <summary>
    /// The address of an entry in the search index, taken apart:
    /// <c>mapi16://{SID}/StoreDisplayName($hash)/StoreType/FolderA/.../EncodedEntryID[/at=EncodedAttachID:FileName]</c>.
    /// StoreType is 0 for a store of the user's own, 1 for a shared mailbox and 2 for the favorites of the public folders. An
    /// attachment has an entry of its own, with <c>/at=</c> behind the address of its mail.
    /// </summary>
    public sealed class MapiItemUrl
    {
        private MapiItemUrl(
            string raw,
            string scheme,
            string sidSegment,
            string storeSegment,
            string storeDisplayName,
            string? storeUrlHash,
            int? storeType,
            IReadOnlyList<string> folderSegments,
            string? encodedItemSegment,
            bool isAttachment,
            string? encodedAttachmentId,
            string? attachmentFileName,
            string? parentItemUrl)
        {
            Raw = raw;
            Scheme = scheme;
            SidSegment = sidSegment;
            StoreSegment = storeSegment;
            StoreDisplayName = storeDisplayName;
            StoreUrlHash = storeUrlHash;
            StoreType = storeType;
            FolderSegments = folderSegments;
            EncodedItemSegment = encodedItemSegment;
            IsAttachment = isAttachment;
            EncodedAttachmentId = encodedAttachmentId;
            AttachmentFileName = attachmentFileName;
            ParentItemUrl = parentItemUrl;
        }

        /// <summary>The address as it came.</summary>
        public string Raw { get; }

        /// <summary>Such as <c>mapi16</c>.</summary>
        public string Scheme { get; }

        /// <summary>The user's SID in its braces: <c>{S-1-5-21-...}</c>.</summary>
        public string SidSegment { get; }

        /// <summary>As the index spells it, such as <c>alice@example.com($deadbeef)</c>.</summary>
        public string StoreSegment { get; }

        /// <summary>
        /// The store's name as Outlook has it: without <c>($hash)</c> and decoded (<see cref="MapiUrlSegment.Decode"/>).
        /// </summary>
        public string StoreDisplayName { get; }

        /// <summary>The hex digits in <c>($hash)</c>.</summary>
        public string? StoreUrlHash { get; }

        /// <summary>0, 1 or 2, as above; null when the address has none.</summary>
        public int? StoreType { get; }

        /// <summary>
        /// The folders from the store's top down, each decoded (<see cref="MapiUrlSegment.Decode"/>): by their names as Outlook
        /// has them, because they are compared with what Outlook gives and shown to people.
        /// </summary>
        public IReadOnlyList<string> FolderSegments { get; }

        /// <summary>The mail's entry id as the address spells it; null when the address is that of a folder.</summary>
        public string? EncodedItemSegment { get; }

        /// <summary>Whether it is the address of an attachment.</summary>
        public bool IsAttachment { get; }

        /// <summary>An attachment's id as the address spells it, between <c>/at=</c> and <c>:</c>.</summary>
        public string? EncodedAttachmentId { get; }

        /// <summary>An attachment's file name, behind the <c>:</c>.</summary>
        public string? AttachmentFileName { get; }

        /// <summary>The address of the mail an attachment is in.</summary>
        public string? ParentItemUrl { get; }

        /// <summary>The mail's entry id; for an attachment that of the mail it is in.</summary>
        public bool TryDecodeEntryId(out DecodedEntryId? decoded)
        {
            return EntryIdCodec.TryDecodeMessageEntryId(EncodedItemSegment, out decoded);
        }

        /// <summary>Takes an address apart. False for one that does not have the form above.</summary>
        public static bool TryParse(string? url, out MapiItemUrl? parsed)
        {
            parsed = null;
            if (string.IsNullOrWhiteSpace(url))
            {
                return false;
            }

            int schemeEnd = url!.IndexOf("://", StringComparison.Ordinal);
            if (schemeEnd <= 0)
            {
                return false;
            }

            string scheme = url.Substring(0, schemeEnd);
            if (!scheme.StartsWith("mapi", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string rest = url.Substring(schemeEnd + 3);
            string[] segments = rest.Split('/');
            if (segments.Length < 2 || segments[0].Length == 0 || segments[1].Length == 0)
            {
                return false;
            }

            string sidSegment = segments[0];
            string storeSegment = segments[1];
            SplitStoreSegment(storeSegment, out string storeDisplayName, out string? storeUrlHash);

            int? storeType = null;
            int folderStart = 2;
            if (segments.Length > 2 && int.TryParse(segments[2], NumberStyles.None, CultureInfo.InvariantCulture, out int typeValue))
            {
                storeType = typeValue;
                folderStart = 3;
            }

            // Attachment suffix: "at=<encodedId>:<filename>", directly behind the mail's own segment. The file name runs to
            // the end of the URL: the index writes it as it is, so a '/' in it, and even an "/at=", belongs to the name.
            bool isAttachment = false;
            string? encodedAttachmentId = null;
            string? attachmentFileName = null;
            string? parentItemUrl = null;
            int end = segments.Length;
            int suffix = AttachmentSegment(segments, folderStart);
            if (suffix > 0)
            {
                parentItemUrl = scheme + "://" + string.Join("/", segments, 0, suffix);
                string at = url.Substring(parentItemUrl.Length + 4);
                int colon = at.IndexOf(':');
                if (colon >= 0)
                {
                    encodedAttachmentId = at.Substring(0, colon);
                    attachmentFileName = at.Substring(colon + 1);
                }
                else
                {
                    encodedAttachmentId = at;
                }

                isAttachment = true;
                end = suffix;
            }

            // The last part is a mail's entry id when it decodes to one. Otherwise the address is a folder's.
            string? encodedItemSegment = null;
            if (end > folderStart)
            {
                string candidate = segments[end - 1];
                if (EntryIdCodec.TryDecodeMessageEntryId(candidate, out _))
                {
                    encodedItemSegment = candidate;
                    end--;
                }
                else if (candidate.StartsWith("at=", StringComparison.Ordinal))
                {
                    // An /at= suffix without a decodable parent segment is malformed.
                    return false;
                }
            }

            List<string> folders = new List<string>();
            for (int i = folderStart; i < end; i++)
            {
                folders.Add(MapiUrlSegment.Decode(segments[i]));
            }

            parsed = new MapiItemUrl(
                url,
                scheme,
                sidSegment,
                storeSegment,
                storeDisplayName,
                storeUrlHash,
                storeType,
                folders,
                encodedItemSegment,
                isAttachment,
                encodedAttachmentId,
                attachmentFileName,
                parentItemUrl);
            return true;
        }

        /// <summary>
        /// The first segment that begins an attachment suffix - <c>at=</c> behind a segment that decodes as a mail's
        /// EntryID - or -1. A folder may be called <c>at=...</c> too, but no mail stands in front of it.
        /// </summary>
        private static int AttachmentSegment(string[] segments, int folderStart)
        {
            for (int i = folderStart + 1; i < segments.Length; i++)
            {
                if (segments[i].StartsWith("at=", StringComparison.Ordinal)
                    && EntryIdCodec.TryDecodeMessageEntryId(segments[i - 1], out _))
                {
                    return i;
                }
            }

            return -1;
        }

        /// <summary>Splits <c>name($hash)</c> into the store's name, decoded, and the hash.</summary>
        private static void SplitStoreSegment(string storeSegment, out string displayName, out string? urlHash)
        {
            displayName = storeSegment;
            urlHash = null;

            int open = storeSegment.LastIndexOf("($", StringComparison.Ordinal);
            if (open >= 0 && storeSegment.EndsWith(")", StringComparison.Ordinal))
            {
                string candidate = storeSegment.Substring(open + 2, storeSegment.Length - open - 3);
                if (candidate.Length > 0 && Hex.IsAllDigits(candidate))
                {
                    displayName = storeSegment.Substring(0, open).TrimEnd();
                    urlHash = candidate;
                }
            }

            displayName = MapiUrlSegment.Decode(displayName);
        }

        /// <summary>The address of the whole store, for a SCOPE condition.</summary>
        public string StorePrefix => Scheme + "://" + SidSegment + "/" + StoreSegment;

        /// <summary>
        /// The <c>System.ItemFolderPathDisplay</c> of the items in the folder with this address: <c>/</c> and the store's name,
        /// and behind it the folders. They are names and not as the address spells them: <c>.../0/50%25 off</c> gives
        /// <c>/account/50% off</c>. False for what is not an address.
        /// <para>
        /// It is made from the address because in a shared mailbox the first name is that of the account it is opened with:
        /// <c>/account/shared mailbox/folder</c>. A path that begins with the shared mailbox's own name finds nothing, without an
        /// error.
        /// </para>
        /// </summary>
        public static bool TryBuildFolderPathDisplay(string? folderScopeUrl, out string? displayPath)
        {
            displayPath = null;
            if (string.IsNullOrWhiteSpace(folderScopeUrl))
            {
                return false;
            }

            // Not trimmed at its end: a folder's name can end with a space, which the index keeps, and without it nothing in that
            // folder is found. A '/' at the end belongs to no name, because one in a name is spelled %2F.
            string url = folderScopeUrl!.TrimStart().TrimEnd('/');
            int schemeEnd = url.IndexOf("://", StringComparison.Ordinal);
            if (schemeEnd <= 0 || !url.Substring(0, schemeEnd).StartsWith("mapi", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string[] segments = url.Substring(schemeEnd + 3).Split('/');
            if (segments.Length < 2 || segments[0].Length == 0 || segments[1].Length == 0)
            {
                return false;
            }

            SplitStoreSegment(segments[1], out string storeDisplayName, out _);

            // What stands behind the store is its type, when there is one, and then the folders. The address of a store alone has
            // neither.
            int folderStart = 2;
            if (segments.Length > 2 && int.TryParse(segments[2], NumberStyles.None, CultureInfo.InvariantCulture, out _))
            {
                folderStart = 3;
            }

            StringBuilder path = new StringBuilder("/").Append(storeDisplayName);
            for (int i = folderStart; i < segments.Length; i++)
            {
                if (segments[i].Length == 0)
                {
                    continue;
                }

                path.Append('/').Append(MapiUrlSegment.Decode(segments[i]));
            }

            displayPath = path.ToString();
            return true;
        }
    }
}
