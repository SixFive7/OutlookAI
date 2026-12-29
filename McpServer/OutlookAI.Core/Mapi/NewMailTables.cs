using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>A folder of a mailbox that holds nothing a check of new mail is after.</summary>
    internal readonly struct QuietFolder
    {
        internal QuietFolder(string entryId, string name)
        {
            EntryId = entryId;
            Name = name;
        }

        /// <summary>The folder's id as Outlook gives it.</summary>
        internal string EntryId { get; }

        /// <summary>The folder's name.</summary>
        internal string Name { get; }
    }

    /// <summary>
    /// Which of the folders a check of new mail reads hold nothing for it. Outlook takes some thirty calls for one folder, from another
    /// process, to say that nothing came in, which is what a check finds in nearly all of them. A folder that is not here has something, or
    /// did not say, and Outlook is asked for it.
    /// </summary>
    internal static class NewMailTables
    {
        private const uint TopFolder = 0x35E00102; // PR_IPM_SUBTREE_ENTRYID
        private const uint OwnEntryId = 0x0FFF0102; // PR_ENTRYID
        private const uint Name = 0x3001001F; // PR_DISPLAY_NAME_W
        private const uint Received = 0x0E060040; // PR_MESSAGE_DELIVERY_TIME
        private const uint Sent = 0x00390040; // PR_CLIENT_SUBMIT_TIME

        private static readonly IReadOnlyDictionary<int, QuietFolder> None = new Dictionary<int, QuietFolder>();

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in their order, by the numbers of <paramref name="folders"/>. Never throws.
        /// </summary>
        /// <param name="sinceUtc">For each mailbox, from when on a mail is new.</param>
        /// <param name="folders">The default folders to look in, by Outlook's numbers, and whether any item in one counts, however old.</param>
        internal static IReadOnlyList<IReadOnlyDictionary<int, QuietFolder>> Read(
            string profile, IReadOnlyList<ComMailboxToCount> mailboxes, IReadOnlyList<DateTime> sinceUtc,
            IReadOnlyList<(int Folder, bool AnyItem)> folders, int timeLimitMs)
        {
            return MapiQuestions.Ask(
                profile, mailboxes, onTheServer: false, timeLimitMs, (mapi, store, i) => QuietIn(mapi, store, sinceUtc[i], folders), _ => None);
        }

        private static IReadOnlyDictionary<int, QuietFolder> QuietIn(
            OutlookMapiLibrary mapi, IMapiStore store, DateTime sinceUtc, IReadOnlyList<(int Folder, bool AnyItem)> folders)
        {
            if (MapiRows.PropertyOf(store.GetProps, mapi, TopFolder).Value is not byte[] { Length: > 0 } top)
            {
                return None;
            }

            MapiSpecialFolderStore special = new MapiSpecialFolderStore(mapi, store, top);
            Dictionary<int, QuietFolder> quiet = new Dictionary<int, QuietFolder>();
            foreach ((int number, bool anyItem) in folders)
            {
                object? folder = null;
                try
                {
                    if (SpecialFolders.Resolve(special, number, out folder, out _) == OutlookComSession.DefaultFolderResolution.Resolved
                        && !HoldsAny((IMapiFolder)folder!, mapi, anyItem ? (DateTime?)null : sinceUtc))
                    {
                        object?[] own = MapiRows.PropertiesOf(((IMapiFolder)folder!).GetProps, mapi, OwnEntryId, Name);
                        if (own[0] is byte[] { Length: > 0 } id && own[1] is string { Length: > 0 } name)
                        {
                            quiet.Add(number, new QuietFolder(Hex.Upper(id), name));
                        }
                    }
                }
                catch (COMException)
                {
                    // Outlook is asked for this folder.
                }
                finally
                {
                    ComObjects.Release(folder);
                }
            }

            return quiet;
        }

        private static bool HoldsAny(IMapiFolder folder, OutlookMapiLibrary mapi, DateTime? sinceUtc)
        {
            MapiRows.Check("GetContentsTable", folder.GetContentsTable(MapiQuestions.Unicode, out IMapiTable? table));
            try
            {
                if (sinceUtc is DateTime since)
                {
                    MapiRows.RestrictToSince(table!, since, Received, Sent);
                }

                return MapiRows.HasRows(table!, mapi, OwnEntryId);
            }
            finally
            {
                ComObjects.Release(table);
            }
        }
    }
}
