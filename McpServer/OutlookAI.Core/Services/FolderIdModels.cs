// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// find_folder's answer: candidates, and nothing is done to them. The caller picks one, asking the user when the
    /// store and path do not make clear which is meant, and acts on it by its folderId.
    /// </summary>
    public sealed class FindFolderOutcome
    {
        public string Name { get; set; } = string.Empty;

        /// <summary>Exact name matches first, then path matches, then partial ones.</summary>
        public IReadOnlyList<FolderCandidateView> Candidates { get; set; } = Array.Empty<FolderCandidateView>();

        /// <summary>How many folders matched in all, more than are listed when <see cref="Truncated"/>.</summary>
        public int Total { get; set; }

        /// <summary>True when more folders matched than are listed.</summary>
        public bool Truncated { get; set; }

        /// <summary>True when the folder walk stopped at its limit, so that a match after it is not listed.</summary>
        public bool? WalkCapReached { get; set; }

        /// <summary>
        /// The folders Outlook would not open: a folder in them can have the name too. Null when every folder opened.
        /// </summary>
        public IReadOnlyList<NotReadView>? FoldersNotRead { get; set; }

        /// <summary>
        /// The stores that would not open, each as its label and what it answered: a folder in them can have the name
        /// too. Null when every store opened.
        /// </summary>
        public IReadOnlyList<string>? StoresUnopened { get; set; }

        /// <summary>What to do next; null when nothing needs saying.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>One folder find_folder offers.</summary>
    public sealed class FolderCandidateView
    {
        /// <summary>What folder_id and parent_id take.</summary>
        public string FolderId { get; set; } = string.Empty;

        public string Name { get; set; } = string.Empty;

        /// <summary>The store's display name, for reading only.</summary>
        public string Store { get; set; } = string.Empty;

        public string? StoreId { get; set; }

        /// <summary>The folder's names from the top of its store, joined by '/', for reading only.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary><c>exact</c> (the name is the text), <c>path</c> (the path ends with it) or <c>partial</c> (the name contains it).</summary>
        public string Match { get; set; } = string.Empty;

        /// <summary>The number of items; null when Outlook did not give it.</summary>
        public long? Items { get; set; }

        /// <summary>The number of unread items; null when Outlook did not give it.</summary>
        public long? Unread { get; set; }
    }

    /// <summary>create_folder's answer.</summary>
    public sealed class CreateFolderOutcome
    {
        /// <summary>Always true: a folder that was not made is an error.</summary>
        public bool Created { get; set; }

        /// <summary>What folder_id takes to move mail into the new folder.</summary>
        public string FolderId { get; set; } = string.Empty;

        /// <summary>The name as Outlook gives it back.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>The folder's names from the top of its store, joined by '/', for reading only.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>The store's display name, for reading only.</summary>
        public string Store { get; set; } = string.Empty;

        public string? StoreId { get; set; }

        /// <summary>The parent's ID, as it was asked.</summary>
        public string ParentId { get; set; } = string.Empty;

        /// <summary>The parent's names joined by '/'; empty for the top of the store.</summary>
        public string ParentFolder { get; set; } = string.Empty;
    }
}
