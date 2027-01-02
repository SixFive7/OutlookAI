// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>The repairs of <c>fix_search</c>, by the names its <c>fix</c> argument takes.</summary>
    public static class SearchFixNames
    {
        public const string Tool = "fix_search";

        /// <summary>Moves the mails of one folder that Windows Search cannot read to <see cref="NotSearchableFolder"/>.</summary>
        public const string MoveUnreadableMail = "move_unreadable_mail";

        public const string RestartWindowsSearch = "restart_windows_search";

        /// <summary>Sets an account to keep all its mail on this PC.</summary>
        public const string KeepAllMail = "keep_all_mail";

        /// <summary>Leaves a mailbox out of searches until it can be searched again.</summary>
        public const string LeaveMailboxOut = "leave_mailbox_out";
    }

    /// <summary>
    /// The folder at the top of a mailbox that takes the mails Windows Search cannot read. What the index lacks of it, and of the folders
    /// below it, makes no search refuse (<see cref="MailboxVerdict.SetAside"/>). It goes by its place: a folder of this name anywhere else
    /// is a folder like any other.
    /// </summary>
    public static class NotSearchableFolder
    {
        /// <summary>Its name, the same in every language, so that it is one folder whatever language Outlook runs in.</summary>
        public const string Name = "Not searchable";

        /// <summary>Whether a folder, by its names from the top of the mailbox down, is this folder or stands in it.</summary>
        public static bool Holds(IReadOnlyList<string> names) => names.Count > 0 && string.Equals(names[0], Name, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// The same by its path below the mailbox (<c>Inbox/Sub</c>) and its own name, where the names above it are not known. A name can hold a
        /// <c>/</c>, so a folder at the top can have a path that only looks as if it stood in this one: then its name is its whole path.
        /// </summary>
        public static bool Holds(string path, string? name = null)
        {
            return path.StartsWith(Name, StringComparison.OrdinalIgnoreCase)
                && (path.Length == Name.Length || (path[Name.Length] == '/' && path != name));
        }
    }
}
