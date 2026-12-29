using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Mapi
{
    /// <summary>One of a mailbox's default folders, as the mailbox itself has it.</summary>
    internal sealed class DefaultFolder
    {
        internal DefaultFolder(string entryId, string name, long? items)
        {
            EntryId = entryId;
            Name = name;
            Items = items;
        }

        /// <summary>The folder's id as Outlook gives it.</summary>
        internal string EntryId { get; }

        /// <summary>The folder's name.</summary>
        internal string Name { get; }

        /// <summary>How many items it holds; null when it does not say.</summary>
        internal long? Items { get; }
    }

    /// <summary>
    /// Which folders of a mailbox are its default ones, and how many items each holds, for the check of new mail. Outlook takes up to a
    /// dozen calls from another process to say so of one folder. Whether something came in is left to Outlook: a list of a folder's newest
    /// mails is ready there, and has to be made in a session of our own, for a folder of 88,000 mails in 99 seconds (measured 2026-12-29).
    /// </summary>
    internal static class DefaultFolders
    {
        private const uint Name = 0x3001001F; // PR_DISPLAY_NAME_W
        private const uint Items = 0x36020003; // PR_CONTENT_COUNT

        private static readonly IReadOnlyDictionary<int, DefaultFolder> None = new Dictionary<int, DefaultFolder>();

        /// <summary>
        /// Reads them for each of <paramref name="mailboxes"/>, in their order, by Outlook's numbers for them. One that is not there did not
        /// say, or the mailbox has none: Outlook tells which. Never throws.
        /// </summary>
        internal static IReadOnlyList<IReadOnlyDictionary<int, DefaultFolder>> Read(
            string profile, IReadOnlyList<ComMailboxToCount> mailboxes, IReadOnlyList<int> folders, int timeLimitMs)
        {
            return MapiQuestions.Ask(profile, mailboxes, onTheServer: false, timeLimitMs, (mapi, store, i) => FoldersOf(mapi, store, mailboxes[i].TopFolderEntryId, folders), _ => None);
        }

        private static IReadOnlyDictionary<int, DefaultFolder> FoldersOf(
            OutlookMapiLibrary mapi, IMapiStore store, string? topFolderEntryId, IReadOnlyList<int> folders)
        {
            if (!Hex.TryDecode(topFolderEntryId, out byte[] top) || top.Length == 0)
            {
                return None;
            }

            MapiSpecialFolderStore special = new MapiSpecialFolderStore(mapi, store, top);
            Dictionary<int, DefaultFolder> found = new Dictionary<int, DefaultFolder>();
            foreach (int number in folders)
            {
                object? folder = null;
                try
                {
                    if (SpecialFolders.Resolve(special, number, out folder, out _) != OutlookComSession.DefaultFolderResolution.Resolved)
                    {
                        continue;
                    }

                    object?[] own = MapiRows.PropertiesOf(((IMapiFolder)folder!).GetProps, mapi, Name, Items);
                    if (special.EntryIdOf(folder!) is string id && own[0] is string { Length: > 0 } name)
                    {
                        found.Add(number, new DefaultFolder(id, name, own[1] is int items && items >= 0 ? items : (long?)null));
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

            return found;
        }
    }
}
