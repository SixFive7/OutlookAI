// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What the tools for accounts, mailboxes, folders and signatures answer.

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>One account of list_accounts.</summary>
    public sealed class AccountView
    {
        public string? SmtpAddress { get; set; }

        public string? DisplayName { get; set; }

        /// <summary>The mailbox its new mail comes in.</summary>
        public string? DeliveryStore { get; set; }

        /// <summary>The ID of that mailbox, for store_id.</summary>
        public string? DeliveryStoreId { get; set; }

        /// <summary>Why nothing else is known of this account; absent for one that Outlook opened.</summary>
        public string? OpenFailure { get; set; }
    }

    /// <summary>One mailbox of list_accounts.</summary>
    public sealed class StoreView
    {
        /// <summary>
        /// The ID of the mailbox, which every store_id argument takes. Names are for reading: two mailboxes can have
        /// one.
        /// </summary>
        public string? StoreId { get; set; }

        /// <summary>
        /// The ID of the top of its folders. As parent_id of create_folder it makes a folder at the top. Null when
        /// Outlook did not give it.
        /// </summary>
        public string? RootFolderId { get; set; }

        /// <summary>The name of the mailbox, for reading.</summary>
        public string DisplayName { get; set; } = string.Empty;

        /// <summary>
        /// True when <see cref="DisplayName"/> is a label (<c>Com.StoreNaming</c>), because Outlook did not give the
        /// real name. Null otherwise.
        /// </summary>
        public bool? NameUnreadable { get; set; }

        /// <summary>True for the mailbox of somebody else.</summary>
        public bool IsDelegate { get; set; }

        /// <summary>
        /// What Outlook says of Cached Exchange Mode. Of a shared mailbox it says false also when its mail is on this
        /// PC.
        /// </summary>
        public bool? IsCachedExchange { get; set; }

        /// <summary>What kind of store it is, one of <see cref="Com.StoreTypes"/>.</summary>
        public int? ExchangeStoreType { get; set; }

        /// <summary>
        /// True for a mailbox that Outlook reads from the server and does not keep on this PC, such as an online
        /// archive. Local search does not see it. Never true for a data file.
        /// </summary>
        public bool OnlineOnly { get; set; }

        /// <summary>
        /// The name of the mailbox this is a second view of. Exchange adds an entry for a mailbox to an account with
        /// full access to it, and the profile then has that mailbox twice. Both have its one storeId, and list_folders,
        /// find_folder and search cover it once, by its own entry. Null for that entry.
        /// </summary>
        public string? SecondViewOf { get; set; }

        /// <summary>
        /// False when the index holds nothing of it, so that search cannot cover it: it is <see cref="OnlineOnly"/>, it
        /// has no mail, or Windows Search has not taken it in.
        /// </summary>
        public bool LocallySearchable { get; set; }

        /// <summary>Whether the index holds anything of it; null when that is not known.</summary>
        public bool? InLocalIndex { get; set; }

        /// <summary>Set when the user left this mailbox out of searches.</summary>
        public LeftOutOfSearchesView? LeftOutOfSearches { get; set; }

        /// <summary>
        /// Why the mailbox did not open, in words; null when it did. It has a label for a name (nameUnreadable) and no
        /// storeId, nothing in it can be searched or opened, and the other fields say nothing of it.
        /// </summary>
        public string? OpenFailure { get; set; }

        /// <summary>
        /// The account whose own mailbox this is, where that can be told and it did not open; null otherwise.
        /// </summary>
        public string? MailboxOfAccount { get; set; }
    }

    /// <summary>One mailbox that did not open, in outlook_health.</summary>
    public sealed class StoreNotOpenedView
    {
        /// <summary>Its place in Outlook's list, from 1, which is the order of the profile.</summary>
        public int? Position { get; set; }

        /// <summary>Its label; a mailbox that does not open gives no name.</summary>
        public string Store { get; set; } = string.Empty;

        /// <summary>What Outlook said, such as <c>COMException 0x80040111</c>.</summary>
        public string Failure { get; set; } = string.Empty;

        /// <summary>What that means, in words.</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>The account whose own mailbox it is, when that can be told.</summary>
        public string? MailboxOfAccount { get; set; }
    }

    /// <summary>What list_accounts answers.</summary>
    public sealed class AccountsOutcome
    {
        public IReadOnlyList<AccountView> Accounts { get; set; } = Array.Empty<AccountView>();

        /// <summary>Every mailbox that is open: those of the accounts, shared ones and data files.</summary>
        public IReadOnlyList<StoreView> Stores { get; set; } = Array.Empty<StoreView>();
    }

    /// <summary>One signature of list_signatures.</summary>
    public sealed class SignatureView
    {
        /// <summary>Its name, for the <c>signature</c> argument of the draft tools.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>Its first lines, which show its language and purpose.</summary>
        public string? Excerpt { get; set; }

        /// <summary>The formats it has: html, rtf, text. A mail in a format it lacks gets no signature.</summary>
        public IReadOnlyList<string> Formats { get; set; } = Array.Empty<string>();

        /// <summary>How many pictures it has; null for none.</summary>
        public int? Pictures { get; set; }

        /// <summary>
        /// For Outlook's copy of a roaming signature, "Name (address)": the account it belongs to, the only one that
        /// can use it while roaming is possible. Null for a signature of this PC.
        /// </summary>
        public string? Account { get; set; }

        /// <summary>
        /// True for a copy of a signature that is kept in a mailbox. Outlook manages it, so OutlookAI does not change
        /// it.
        /// </summary>
        public bool? ManagedInMailbox { get; set; }

        /// <summary>Where it is a default.</summary>
        public IReadOnlyList<SignatureDefaultUseView>? DefaultFor { get; set; }
    }

    /// <summary>One place where a signature is a default.</summary>
    public sealed class SignatureDefaultUseView
    {
        public string Profile { get; set; } = string.Empty;

        public string Account { get; set; } = string.Empty;

        /// <summary>new or reply.</summary>
        public string Scope { get; set; } = string.Empty;
    }

    /// <summary>One account of a profile in list_signatures, with its default signatures.</summary>
    public sealed class SignatureAccountView
    {
        /// <summary>Its address, for default_for.account.</summary>
        public string Account { get; set; } = string.Empty;

        /// <summary>pop3, imap or exchange.</summary>
        public string? Kind { get; set; }

        /// <summary>
        /// Its name in the profile, when that is not the address, as for an Exchange account that was added by an
        /// alias.
        /// </summary>
        public string? AccountName { get; set; }

        /// <summary>Its own default for a new mail in this profile; null for none.</summary>
        public string? NewMessage { get; set; }

        /// <summary>Its own default for a reply or forward in this profile; null for none.</summary>
        public string? ReplyForward { get; set; }

        /// <summary>What a new mail from this account gets when no signature is given; null for none.</summary>
        public string? EffectiveNewMessage { get; set; }

        /// <summary>What a reply or forward from this account gets when no signature is given; null for none.</summary>
        public string? EffectiveReplyForward { get; set; }

        /// <summary>
        /// Where those two come from: account, or the policy that turns signatures off (cloudPolicy or groupPolicy). A
        /// default set by a policy is never used, because Outlook does not use one either.
        /// </summary>
        public string? DefaultsFrom { get; set; }

        /// <summary>False when manage_signature refuses to change this account's defaults; <see cref="DefaultsLocked"/> says why.</summary>
        public bool DefaultsEditable { get; set; }

        /// <summary>Why the defaults cannot be changed here, when they cannot.</summary>
        public string? DefaultsLocked { get; set; }
    }

    /// <summary>One Outlook profile in list_signatures.</summary>
    public sealed class SignatureProfileView
    {
        /// <summary>Its name, for default_for.profile.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>True for the profile Outlook starts with when nothing else is said.</summary>
        public bool? Default { get; set; }

        /// <summary>True for the profile that Outlook has open now, whose defaults the draft tools use.</summary>
        public bool? Running { get; set; }

        public IReadOnlyList<SignatureAccountView> Accounts { get; set; } = Array.Empty<SignatureAccountView>();
    }

    /// <summary>The folder of the signatures, in list_signatures.</summary>
    public sealed class SignatureFolderView
    {
        public string Path { get; set; } = string.Empty;

        /// <summary>registry (Outlook's own value Common\General\Signatures) or default.</summary>
        public string Source { get; set; } = "default";

        /// <summary>False when there is no such folder yet, because no signature was ever made.</summary>
        public bool Exists { get; set; }
    }

    /// <summary>What the administrator set for signatures, in list_signatures.</summary>
    public sealed class SignaturePolicyView
    {
        /// <summary>True when a policy turns signatures off.</summary>
        public bool? SignaturesDisabled { get; set; }

        /// <summary>cloudPolicy or groupPolicy, for <see cref="SignaturesDisabled"/>.</summary>
        public string? DisabledBy { get; set; }

        /// <summary>The signature set for new mail of every account.</summary>
        public string? NewMessage { get; set; }

        /// <summary>cloudPolicy, groupPolicy or preference.</summary>
        public string? NewMessageFrom { get; set; }

        /// <summary>The signature set for replies and forwards of every account.</summary>
        public string? ReplyForward { get; set; }

        /// <summary>cloudPolicy, groupPolicy or preference.</summary>
        public string? ReplyForwardFrom { get; set; }
    }

    /// <summary>Whether signatures roam on this PC, in list_signatures.</summary>
    public sealed class SignatureRoamingView
    {
        /// <summary>off, possible or unknown, which counts as possible.</summary>
        public string State { get; set; } = "unknown";

        public string Reason { get; set; } = string.Empty;
    }

    /// <summary>One picture file of a signature, in list_signatures with a name.</summary>
    public sealed class SignaturePictureView
    {
        /// <summary>Its name in the folder, for the <c>pictures</c> argument.</summary>
        public string File { get; set; } = string.Empty;

        public string Path { get; set; } = string.Empty;

        public long Bytes { get; set; }

        /// <summary>Such as image/png.</summary>
        public string ContentType { get; set; } = string.Empty;

        /// <summary>In pixels, where the file says so.</summary>
        public int? Width { get; set; }

        /// <summary>In pixels, where the file says so.</summary>
        public int? Height { get; set; }

        /// <summary>True when the HTML shows it.</summary>
        public bool ReferencedByHtml { get; set; }
    }

    /// <summary>One picture in the RTF of a signature, in list_signatures with a name.</summary>
    public sealed class SignatureRtfPictureView
    {
        /// <summary>N in <c>[[picture:N]]</c>.</summary>
        public int Number { get; set; }

        /// <summary>png, jpeg, emf, wmf, bitmap or unknown.</summary>
        public string Kind { get; set; } = string.Empty;

        public int Bytes { get; set; }

        /// <summary>As shown, in pixels at 96 dpi, where the RTF says so.</summary>
        public int? Width { get; set; }

        /// <summary>As shown, in pixels at 96 dpi, where the RTF says so.</summary>
        public int? Height { get; set; }

        /// <summary>Of its bytes, which equals that of a picture file when they are the same picture.</summary>
        public string Sha256 { get; set; } = string.Empty;
    }

    /// <summary>One signature in full, in list_signatures with a name.</summary>
    public sealed class SignatureDetailView
    {
        public string Name { get; set; } = string.Empty;

        /// <summary>The formats it has.</summary>
        public IReadOnlyList<string> Formats { get; set; } = Array.Empty<string>();

        /// <summary>
        /// The source of the .htm file as text. Pictures are referenced as <see cref="PictureReference"/>&lt;file&gt;.
        /// </summary>
        public string? Html { get; set; }

        /// <summary>The encoding of the .htm file, which a change keeps.</summary>
        public string? HtmlEncoding { get; set; }

        /// <summary>
        /// The source of the .rtf file, with <c>[[picture:N]]</c> for each picture in it. Sent back as body_rtf, each
        /// of these that is still in it becomes the same picture again.
        /// </summary>
        public string? Rtf { get; set; }

        /// <summary>The text of the .txt file.</summary>
        public string? Text { get; set; }

        /// <summary>The encoding of the .txt file, which a change keeps.</summary>
        public string? TextEncoding { get; set; }

        /// <summary>
        /// How the HTML refers to a picture of this signature: its folder, such as <c>Name_files/</c>, URL-encoded.
        /// </summary>
        public string PictureReference { get; set; } = string.Empty;

        /// <summary>The pictures in its folder.</summary>
        public IReadOnlyList<SignaturePictureView>? Pictures { get; set; }

        /// <summary>The other files in that folder, such as Word's filelist.xml, which are kept as they are.</summary>
        public IReadOnlyList<string>? OtherFiles { get; set; }

        /// <summary>Pictures that the HTML refers to and the folder lacks.</summary>
        public IReadOnlyList<string>? MissingPictures { get; set; }

        /// <summary>The pictures in the RTF.</summary>
        public IReadOnlyList<SignatureRtfPictureView>? RtfPictures { get; set; }

        /// <summary>For a roaming signature, the account it belongs to.</summary>
        public string? Account { get; set; }

        /// <summary>True for Outlook's copy of a signature in a mailbox, which OutlookAI does not change.</summary>
        public bool? ManagedInMailbox { get; set; }

        /// <summary>Where it is a default.</summary>
        public IReadOnlyList<SignatureDefaultUseView>? DefaultFor { get; set; }

        /// <summary>
        /// The formats that were cut because they are too long. Those are changed with <c>replace</c> and not sent back
        /// whole.
        /// </summary>
        public IReadOnlyList<string>? Truncated { get; set; }
    }

    /// <summary>What list_signatures answers.</summary>
    public sealed class SignaturesOutcome
    {
        /// <summary>The signatures by name.</summary>
        public IReadOnlyList<SignatureView> Signatures { get; set; } = Array.Empty<SignatureView>();

        /// <summary>Every Outlook profile with its accounts and their defaults.</summary>
        public IReadOnlyList<SignatureProfileView> Profiles { get; set; } = Array.Empty<SignatureProfileView>();

        /// <summary>The profile Outlook starts with, when one is set.</summary>
        public string? DefaultProfile { get; set; }

        /// <summary>The profile that Outlook has open, when it runs and answered.</summary>
        public string? RunningProfile { get; set; }

        /// <summary>Why <see cref="RunningProfile"/> is missing.</summary>
        public string? RunningProfileNote { get; set; }

        public SignatureFolderView Folder { get; set; } = new SignatureFolderView();

        /// <summary>What the administrator set; null when nothing is.</summary>
        public SignaturePolicyView? Policy { get; set; }

        public SignatureRoamingView Roaming { get; set; } = new SignatureRoamingView();

        /// <summary>The signature that was asked for by name, in full.</summary>
        public SignatureDetailView? Signature { get; set; }

        public string? Note { get; set; }

        /// <summary>Parts of the settings that could not be read.</summary>
        public IReadOnlyList<string>? Problems { get; set; }
    }

    /// <summary>How often one <c>replace</c> of manage_signature was done, in each format.</summary>
    public sealed class SignatureReplacementView
    {
        public string Find { get; set; } = string.Empty;

        /// <summary>In the .htm file; null when there is none.</summary>
        public int? Html { get; set; }

        /// <summary>In the .rtf file; null when there is none.</summary>
        public int? Rtf { get; set; }

        /// <summary>In the .txt file; null when there is none.</summary>
        public int? Text { get; set; }
    }

    /// <summary>What manage_signature answers.</summary>
    public sealed class ManageSignatureOutcome
    {
        /// <summary>What was done: create, update, delete, set_default or clear_default.</summary>
        public string Action { get; set; } = string.Empty;

        public string Name { get; set; } = string.Empty;

        public string? Folder { get; set; }

        /// <summary>The full paths of the files that were written: formats, pictures, Word's filelist.xml.</summary>
        public IReadOnlyList<string>? FilesWritten { get; set; }

        /// <summary>The formats that were written (html, rtf, text); for an update those that changed.</summary>
        public IReadOnlyList<string>? FormatsWritten { get; set; }

        /// <summary>For create, the formats that were made from the others.</summary>
        public IReadOnlyList<string>? FormatsDerived { get; set; }

        public IReadOnlyList<string>? PicturesAdded { get; set; }

        public IReadOnlyList<string>? PicturesReplaced { get; set; }

        public IReadOnlyList<string>? PicturesRemoved { get; set; }

        /// <summary>Each <c>replace</c> and how often it was done.</summary>
        public IReadOnlyList<SignatureReplacementView>? Replacements { get; set; }

        /// <summary>The full paths of what delete removed, files and folders.</summary>
        public IReadOnlyList<string>? FilesDeleted { get; set; }

        /// <summary>
        /// The folder with the files as they were before. Always there for update and delete; for create only when a
        /// folder of pictures was left from before.
        /// </summary>
        public string? BackupPath { get; set; }

        /// <summary>The profile whose default was set or cleared.</summary>
        public string? Profile { get; set; }

        /// <summary>The account whose default was set.</summary>
        public string? DefaultSetForAccount { get; set; }

        /// <summary>For what it was set: new, reply or both.</summary>
        public string? DefaultSetScope { get; set; }

        /// <summary>Every default that was set or cleared, with what it was before.</summary>
        public IReadOnlyList<SignatureDefaultChange>? DefaultsChanged { get; set; }

        /// <summary>The defaults, in any profile, that named a deleted signature and were cleared.</summary>
        public IReadOnlyList<SignatureDefaultChange>? DefaultsCleared { get; set; }

        /// <summary>Such as that Outlook has to start again before it uses a new default.</summary>
        public string? Advice { get; set; }
    }

    /// <summary>One folder of list_folders.</summary>
    public sealed class FolderView
    {
        /// <summary>The ID of the folder, which every folder_id and parent_id argument takes.</summary>
        public string? FolderId { get; set; }

        /// <summary>Its path in the mailbox, with '/' between the names, for reading.</summary>
        public string Path { get; set; } = string.Empty;

        public long? Items { get; set; }

        public long? Unread { get; set; }
    }

    /// <summary>The folders of one mailbox in list_folders.</summary>
    public sealed class StoreFoldersView
    {
        public string? StoreId { get; set; }

        /// <summary>The ID of the top of its folders, as parent_id to make a folder there.</summary>
        public string? RootFolderId { get; set; }

        public string Store { get; set; } = string.Empty;

        /// <summary>
        /// True when <see cref="Store"/> is a label (<c>Com.StoreNaming</c>), because Outlook did not give the name.
        /// Null otherwise.
        /// </summary>
        public bool? NameUnreadable { get; set; }

        /// <summary>Its folders on this page.</summary>
        public IReadOnlyList<FolderView> Folders { get; set; } = Array.Empty<FolderView>();
    }

    /// <summary>What list_folders answers: all folders, page by page, always in the same order.</summary>
    public sealed class FoldersOutcome
    {
        /// <summary>The folders on this page, by mailbox.</summary>
        public IReadOnlyList<StoreFoldersView> Stores { get; set; } = Array.Empty<StoreFoldersView>();

        /// <summary>
        /// How many folders there are on all pages. There are more when <see cref="WalkCapReached"/> or
        /// <see cref="FoldersNotRead"/> is set.
        /// </summary>
        public int FolderTotal { get; set; }

        /// <summary>Where this page begins; null for the first one.</summary>
        public int? Offset { get; set; }

        /// <summary>
        /// True when folders are missing here: more pages come (<see cref="NextOffset"/>), the walk stopped early
        /// (<see cref="WalkCapReached"/>), or a folder did not open (<see cref="FoldersNotRead"/>). Only for the first
        /// does a next page help.
        /// </summary>
        public bool Truncated { get; set; }

        /// <summary>Where the next page begins; null when there is none.</summary>
        public int? NextOffset { get; set; }

        /// <summary>
        /// True when the walk stopped at <see cref="MailService.FolderWalkAbsoluteCap"/> folders, so that folders or
        /// whole mailboxes are missing. Null otherwise. Another page does not help: the next call stops at the same
        /// place. Listing one mailbox does.
        /// </summary>
        public bool? WalkCapReached { get; set; }

        /// <summary>
        /// The folders that Outlook did not open, or did not list the folders of, so that something is missing. Null
        /// when there are none.
        /// </summary>
        public IReadOnlyList<NotReadView>? FoldersNotRead { get; set; }

        /// <summary>
        /// How many mailboxes are listed under a label, because Outlook did not give their name. Null when none is.
        /// </summary>
        public int? StoresUnnamed { get; set; }

        /// <summary>
        /// The mailboxes whose folders are missing because they did not open, each with what Outlook said. Null when
        /// there are none.
        /// </summary>
        public IReadOnlyList<string>? StoresUnopened { get; set; }

        /// <summary>What to know about folders that are missing here. Null when nothing is.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>What goto_folder answers.</summary>
    public sealed class GotoFolderOutcome
    {
        public string Store { get; set; } = string.Empty;

        public string? StoreId { get; set; }

        /// <summary>The folder that is shown now, as its names joined by '/', for reading.</summary>
        public string? Folder { get; set; }

        /// <summary>The ID of that folder.</summary>
        public string? FolderId { get; set; }

        /// <summary>Outlook's own path of the folder it shows (\\Store\Folder\...).</summary>
        public string? ExplorerFolderPath { get; set; }

        /// <summary>The title of Outlook's window.</summary>
        public string? ExplorerCaption { get; set; }

        /// <summary>Always true: a failure is an error.</summary>
        public bool Displayed { get; set; }
    }
}
