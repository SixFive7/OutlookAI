// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Services
{
    /// <summary>list_contacts' answer.</summary>
    public sealed class ContactListOutcome
    {
        /// <summary>How many contacts fit the filter, on every page together.</summary>
        public int Matched { get; set; }

        /// <summary>The place of the first contact of this page; absent on the first page.</summary>
        public int? Offset { get; set; }

        /// <summary>What to ask for the next page; absent when this page is the last.</summary>
        public int? NextOffset { get; set; }

        /// <summary>Every contacts folder, one without a contact on this page too.</summary>
        public IReadOnlyList<ContactFolderView> Folders { get; set; } = Array.Empty<ContactFolderView>();

        /// <summary>What could not be read; absent when everything was.</summary>
        public IReadOnlyList<NotReadView>? NotRead { get; set; }

        /// <summary>What follows from <see cref="NotRead"/>.</summary>
        public string? Advice { get; set; }
    }

    /// <summary>One contacts folder in a list.</summary>
    public sealed class ContactFolderView
    {
        /// <summary>Its ID: what a contact is created in or moved to.</summary>
        public string? FolderId { get; set; }

        /// <summary>Its path, to read.</summary>
        public string Folder { get; set; } = string.Empty;

        /// <summary>The name of its mailbox, to read.</summary>
        public string? Store { get; set; }

        /// <summary>The mailbox's ID.</summary>
        public string? StoreId { get; set; }

        /// <summary>True for another person's or a shared mailbox.</summary>
        public bool? Shared { get; set; }

        /// <summary>How many of its contacts fit the filter.</summary>
        public int Matched { get; set; }

        /// <summary>Those of them that stand on this page.</summary>
        public IReadOnlyList<ContactRowView> Contacts { get; set; } = Array.Empty<ContactRowView>();
    }

    /// <summary>One contact in a list.</summary>
    public sealed class ContactRowView
    {
        /// <summary>The id that read_contacts and change_contacts take.</summary>
        public string Id { get; set; } = string.Empty;

        /// <summary>Its last change, which a change of it has to give back.</summary>
        public string Mark { get; set; } = string.Empty;

        /// <summary>True for a contact group.</summary>
        public bool? Group { get; set; }

        /// <summary>The filled ones of the fields a list shows, under Outlook's own names.</summary>
        public IReadOnlyDictionary<string, object> Fields { get; set; } = new Dictionary<string, object>();

        /// <summary>The fields whose text goes on after what is here: a list has the first 255 characters.</summary>
        public IReadOnlyList<string>? CutOff { get; set; }
    }

    /// <summary>A mailbox or a folder that could not be read.</summary>
    public sealed class NotReadView
    {
        /// <summary>One for each; null when all was read.</summary>
        internal static IReadOnlyList<NotReadView>? Of(IReadOnlyList<Com.ComNotRead> notRead)
        {
            return notRead.Count == 0
                ? null
                : notRead.Select(n => new NotReadView { Store = n.StoreDisplayName, Folder = n.FolderPath, Reason = n.Reason }).ToList();
        }

        /// <summary>The mailbox.</summary>
        public string? Store { get; set; }

        /// <summary>The folder; absent when it is the whole mailbox.</summary>
        public string? Folder { get; set; }

        /// <summary>Why.</summary>
        public string Reason { get; set; } = string.Empty;
    }

    /// <summary>read_contacts' answer.</summary>
    public sealed class ContactReadOutcome
    {
        /// <summary>The contacts, in the order asked.</summary>
        public IReadOnlyList<ContactView> Contacts { get; set; } = Array.Empty<ContactView>();

        /// <summary>The ids that did not fit in this answer, to ask next; absent when all did.</summary>
        public IReadOnlyList<string>? Next { get; set; }
    }

    /// <summary>One contact, whole - or its id and why it was not read.</summary>
    public sealed class ContactView
    {
        /// <summary>The id, as asked.</summary>
        public string Id { get; set; } = string.Empty;

        /// <summary>Why this contact was not read; everything below is then absent.</summary>
        public string? Error { get; set; }

        /// <summary>Its last change, which a change of it has to give back.</summary>
        public string? Mark { get; set; }

        /// <summary>True for a contact group.</summary>
        public bool? Group { get; set; }

        /// <summary>The ID of the folder it is in.</summary>
        public string? FolderId { get; set; }

        /// <summary>The folder's path, to read.</summary>
        public string? Folder { get; set; }

        /// <summary>The name of its mailbox, to read.</summary>
        public string? Store { get; set; }

        /// <summary>The mailbox's ID.</summary>
        public string? StoreId { get; set; }

        /// <summary>True for another person's or a shared mailbox.</summary>
        public bool? Shared { get; set; }

        /// <summary>Every filled field, under Outlook's own name.</summary>
        public IReadOnlyDictionary<string, object>? Fields { get; set; }

        /// <summary>True when the notes, Body in <see cref="Fields"/>, have formatting, which a new Body takes away.</summary>
        public bool? NotesHaveFormatting { get; set; }

        /// <summary>The fields a person or a program added.</summary>
        public IReadOnlyDictionary<string, string>? OwnFields { get; set; }

        /// <summary>Its attachments, the picture among them.</summary>
        public IReadOnlyList<ContactAttachmentView>? Attachments { get; set; }

        /// <summary>The fields Outlook did not give.</summary>
        public IReadOnlyList<string>? NotRead { get; set; }
    }

    /// <summary>One attachment of a contact.</summary>
    public sealed class ContactAttachmentView
    {
        /// <summary>What save_attachment takes.</summary>
        public int Index { get; set; }

        /// <summary>The file's name.</summary>
        public string? Name { get; set; }

        /// <summary>Its size in bytes.</summary>
        public long? Size { get; set; }

        /// <summary>True for the contact's picture.</summary>
        public bool? Photo { get; set; }
    }

    /// <summary>One entry of change_contacts' <c>changes</c>.</summary>
    public sealed class ContactChangeRequest
    {
        /// <summary>create, change, move or delete.</summary>
        public string? Action { get; set; }

        /// <summary>The contact, for all but create.</summary>
        public string? Id { get; set; }

        /// <summary>The mark it was read with, for all but create.</summary>
        public string? Mark { get; set; }

        /// <summary>The contacts folder to create it in or move it to.</summary>
        public string? FolderId { get; set; }

        /// <summary>The fields to set, by Outlook's own names: a text, a list of texts or yes/no for each.</summary>
        public IReadOnlyDictionary<string, object?>? Fields { get; set; }
    }

    /// <summary>change_contacts' answer.</summary>
    public sealed class ContactChangesOutcome
    {
        /// <summary>What undo_contact_changes takes; absent when nothing was written.</summary>
        public string? Run { get; set; }

        /// <summary>The last day it can be undone.</summary>
        public string? UndoUntil { get; set; }

        /// <summary>How many of the entries were done.</summary>
        public int Done { get; set; }

        /// <summary>What became of each entry, in the order asked.</summary>
        public IReadOnlyList<ContactChangeView> Entries { get; set; } = Array.Empty<ContactChangeView>();

        /// <summary>Which entries this answer has no room for, and what became of them.</summary>
        public string? LeftOut { get; set; }

        /// <summary>Which entries come after the one the run stopped at.</summary>
        public string? NotAttempted { get; set; }
    }

    /// <summary>What became of one entry of a run, or of its undoing.</summary>
    public sealed class ContactChangeView
    {
        /// <summary>The number of the entry, from 1; in an undo, its number in the run that is undone.</summary>
        public int Entry { get; set; }

        /// <summary>What the entry asked; in an undo, what is undone.</summary>
        public string Action { get; set; } = string.Empty;

        /// <summary>Whether it was done.</summary>
        public bool Done { get; set; }

        /// <summary>For one that was not done, or not to the end: unchanged, applied or unknown.</summary>
        public string? Outcome { get; set; }

        /// <summary>Why it was not done, or what went wrong after it was.</summary>
        public string? Error { get; set; }

        /// <summary>In an undo: whose contact it is.</summary>
        public string? Contact { get; set; }

        /// <summary>The contact's id from here on.</summary>
        public string? Id { get; set; }

        /// <summary>Its mark from here on.</summary>
        public string? Mark { get; set; }

        /// <summary>The ID of the folder it was moved to.</summary>
        public string? FolderId { get; set; }

        /// <summary>In an undo: true when the contact was no longer there and was made again from its copy.</summary>
        public bool? MadeAgain { get; set; }

        /// <summary>Each field Outlook stored in another form than asked, or changed without being asked, by name.</summary>
        public IReadOnlyDictionary<string, ContactStoredView>? StoredOtherwise { get; set; }

        /// <summary>The empty fields Outlook filled in by itself, by name.</summary>
        public IReadOnlyDictionary<string, object>? FilledIn { get; set; }
    }

    /// <summary>One value Outlook stored otherwise.</summary>
    public sealed class ContactStoredView
    {
        /// <summary>What was asked; absent when nothing was asked of this field.</summary>
        public object? Asked { get; set; }

        /// <summary>What it was; absent when the field was asked for.</summary>
        public object? Was { get; set; }

        /// <summary>What it is now.</summary>
        public object Stored { get; set; } = string.Empty;
    }

    /// <summary>undo_contact_changes' answer without a run: what can be undone.</summary>
    public sealed class ContactRunsOutcome
    {
        /// <summary>The runs, newest first.</summary>
        public IReadOnlyList<ContactRunView> Runs { get; set; } = Array.Empty<ContactRunView>();

        /// <summary>How many older runs there are, which can be undone by their name as well.</summary>
        public int? Older { get; set; }
    }

    /// <summary>One run of changes, without a name or a value of any contact.</summary>
    public sealed class ContactRunView
    {
        /// <summary>What undo_contact_changes takes.</summary>
        public string Run { get; set; } = string.Empty;

        /// <summary>When it started, UTC.</summary>
        public DateTime WhenUtc { get; set; }

        /// <summary>The last day it can be undone.</summary>
        public string UndoUntil { get; set; } = string.Empty;

        /// <summary>The run it undid itself.</summary>
        public string? Undoes { get; set; }

        /// <summary>How many contacts it created.</summary>
        public int Created { get; set; }

        /// <summary>How many it changed.</summary>
        public int Changed { get; set; }

        /// <summary>How many it moved.</summary>
        public int Moved { get; set; }

        /// <summary>How many it deleted.</summary>
        public int Deleted { get; set; }

        /// <summary>How many entries it was cut off in, so that what became of them is not known.</summary>
        public int? NotKnown { get; set; }

        /// <summary>all or part, once it was undone.</summary>
        public string? Undone { get; set; }
    }

    /// <summary>undo_contact_changes' answer for one run.</summary>
    public sealed class ContactUndoOutcome
    {
        /// <summary>The run that was undone.</summary>
        public string Undid { get; set; } = string.Empty;

        /// <summary>The undoing is a run too: this undoes it again. Absent when nothing was written.</summary>
        public string? Run { get; set; }

        /// <summary>The last day the undoing can be undone.</summary>
        public string? UndoUntil { get; set; }

        /// <summary>How many of the entries were undone.</summary>
        public int Done { get; set; }

        /// <summary>What became of each entry, the last one first, which is the order they are undone in.</summary>
        public IReadOnlyList<ContactChangeView> Entries { get; set; } = Array.Empty<ContactChangeView>();

        /// <summary>Which entries this answer has no room for, and what became of them.</summary>
        public string? LeftOut { get; set; }

        /// <summary>Which entries come after the one the undoing stopped at.</summary>
        public string? NotAttempted { get; set; }
    }
}
