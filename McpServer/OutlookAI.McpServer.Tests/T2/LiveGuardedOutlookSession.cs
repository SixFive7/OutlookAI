// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What a live run on the Exchange VM's test account may do to one item, decided from the item itself: it must be in the
/// hub, its subject must carry the tag and this run's marker (<see cref="LiveRunMarker"/>), and where the operation
/// addresses mail (a reply, a reply-all or a send) its sender and every recipient must be the hub. Anything else is
/// refused, so no untagged item and no other run's item is touched, whatever a test passes.
/// <para>
/// Shared by the in-process guard (<see cref="LiveGuardedOutlookSession"/>) and the gate of the tests' own MCP client
/// (<see cref="StdioHubOnlyGate"/>), which both read the item through the product's own session.
/// </para>
/// </summary>
public sealed class LiveRunItemCheck
{
    /// <summary>Builds the check for one run.</summary>
    /// <param name="hubStoreDisplayName">The hub: the one store whose items may be touched.</param>
    /// <param name="runMarker">This run's marker; every item touched must carry it.</param>
    /// <param name="recipients">The addresses mail may go to: the hub's.</param>
    public LiveRunItemCheck(string hubStoreDisplayName, string runMarker, RecipientAllowlist recipients)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(hubStoreDisplayName);
        ArgumentException.ThrowIfNullOrWhiteSpace(runMarker);
        HubStoreDisplayName = hubStoreDisplayName;
        RunMarker = runMarker;
        Recipients = recipients ?? throw new ArgumentNullException(nameof(recipients));
    }

    /// <summary>The hub.</summary>
    public string HubStoreDisplayName { get; }

    /// <summary>This run's marker.</summary>
    public string RunMarker { get; }

    /// <summary>Whom mail may go to.</summary>
    public RecipientAllowlist Recipients { get; }

    /// <summary>The phrase every refusal of this check carries.</summary>
    public const string Refused = "NOT THIS RUN'S ITEM";

    /// <summary>
    /// The check for this process, or null where there is none: on every machine but the Exchange VM with its test
    /// account.
    /// </summary>
    public static LiveRunItemCheck? Current => CurrentCheck.Value;

    private static readonly Lazy<LiveRunItemCheck?> CurrentCheck = new(
        () => For(LiveTestSettings.Load()), LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>The check <paramref name="settings"/> arm, or null.</summary>
    public static LiveRunItemCheck? For(LiveTestSettings settings)
    {
        RecipientAllowlist? recipients = LiveRecipientGuard.For(settings);
        return recipients == null ? null : new LiveRunItemCheck(settings.TestHubStoreDisplayName, LiveRunMarker.Current, recipients);
    }

    /// <summary>True when <paramref name="subject"/> carries the tag (ordinal) and this run's marker.</summary>
    public bool CarriesTagAndMarker(string? subject)
    {
        return LiveOutlookTestMailer.CarriesSubjectTag(subject)
            && subject.Contains(RunMarker, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The refusal for a subject a test is about to give an item, or null.</summary>
    public string? RefusalForNewSubject(string? subject, string operation)
    {
        return CarriesTagAndMarker(subject)
            ? null
            : Refused + ": '" + operation + "' would make an item whose subject does not carry both "
                + LiveOutlookTestMailer.SubjectTag + " and this run's marker " + RunMarker + " - and an item that does not "
                + "carry both is one no sweep of this run may take back. Put the tag and the fixture's marker in it.";
    }

    /// <summary>A reader of the product's session: the item in one store, or why it was not read.</summary>
    /// <param name="storeId">The store, or null to ask without one.</param>
    /// <param name="error">Why there is no answer.</param>
    private delegate T? Reader<T>(string? storeId, out string? error)
        where T : class;

    /// <summary>
    /// What <paramref name="read"/> gives for an item. An EntryID without its store opens in the default store, and that is not
    /// the hub here: the real mailbox is the profile's first account. So one that does not open there is asked for in the hub
    /// too, and an item of the hub is judged, not passed for want of a store.
    /// </summary>
    private T? Read<T>(IOutlookSession session, string? storeId, Reader<T> read, out string? error)
        where T : class
    {
        T? item = read(storeId, out error);
        return item == null && storeId == null && error == ComErrorTokens.ItemNotFound && HubStoreId(session) is { } hubStoreId
            ? read(hubStoreId, out error)
            : item;
    }

    /// <summary>
    /// The refusal for an item that was not read, or null for one that does not open: the operation that follows cannot find it
    /// either and fails by itself, which the tests that hand in a deleted or made-up id rely on. One that opens and cannot be read
    /// could be anybody's.
    /// </summary>
    private static string? RefusalForUnread(string? error, string what, string operation)
    {
        return error == ComErrorTokens.ItemNotFound
            ? null
            : Refused + ": '" + operation + "' was handed " + what + " that could not be read (" + (error ?? "no reason given") + ").";
    }

    /// <summary>The addresses of an item's recipients. A list that Outlook did not give whole ends with one that is unreadable.</summary>
    private static IEnumerable<string?> AddressesOf(IEnumerable<ComRecipientInfo> recipients, bool complete)
    {
        IEnumerable<string?> addresses = recipients.Select(r => r.Address);
        return complete ? addresses : addresses.Append(null);
    }

    /// <summary>
    /// The refusal for touching the item <paramref name="entryId"/>, or null. Read through the product's own reader; the
    /// subject is matched and never shown. An item that does not open is let through, and one that cannot be read for any other
    /// reason is refused (<see cref="RefusalForUnread"/>).
    /// </summary>
    /// <param name="session">The product's session.</param>
    /// <param name="entryId">The item.</param>
    /// <param name="storeId">Its store, when known.</param>
    /// <param name="operation">What was about to happen.</param>
    /// <param name="addressesMail">True for a reply, a reply-all and a send: sender and recipients must be the
    /// hub.</param>
    public string? RefusalForItem(IOutlookSession session, string entryId, string? storeId, string operation, bool addressesMail)
    {
        ArgumentNullException.ThrowIfNull(session);
        ComItemDetail? item = Read(
            session, storeId, (string? store, out string? why) => session.TryReadItem(entryId, store, false, false, out why), out string? error);
        return item == null
            ? RefusalForUnread(error, "an item", operation)
            : RefusalForReading(
                item.StoreDisplayName, item.Subject, item.SenderAddress, AddressesOf(item.Recipients, item.RecipientsComplete), operation, addressesMail);
    }

    /// <summary>
    /// The refusal for sending the draft <paramref name="entryId"/>, or null. Read as the product reads it when it sends, so the
    /// draft's own recipients decide and not what a test once asked for.
    /// </summary>
    public string? RefusalForSend(IOutlookSession session, string entryId, string? storeId, string operation)
    {
        ArgumentNullException.ThrowIfNull(session);
        ComSendableDraftState? draft = Read(
            session, storeId, (string? store, out string? why) => session.TryGetSendableDraftState(entryId, store, out why), out string? error);
        return draft == null
            ? RefusalForUnread(error, "a draft", operation)
            : RefusalForReading(
                draft.StoreDisplayName, draft.Subject, draft.ResolvedAccountSmtp, AddressesOf(draft.Recipients, draft.RecipientsComplete), operation,
                addressesMail: true);
    }

    /// <summary>
    /// The refusal for a draft that was just made from another mail, or null: what Outlook put on it is read back, because a reply
    /// takes its recipients from the mail it answers. A recipient that Outlook could not resolve has no address, only the name the
    /// test gave, and a name that carries the run's marker resolves to nobody; the draft is judged again before any send.
    /// </summary>
    public string? RefusalForSavedDraft(IOutlookSession session, string entryId, string operation)
    {
        ArgumentNullException.ThrowIfNull(session);
        ComDraftInfo? draft = Read(
            session, null, (string? store, out string? why) => session.TryGetMailInfo(entryId, store, out why), out string? error);
        if (draft == null)
        {
            return Refused + ": '" + operation + "' saved a draft that could not be read back (" + (error ?? "no reason given")
                + "), so nothing here can say whom it is addressed to.";
        }

        IEnumerable<string?> recipients = draft.Recipients.Select(r => string.IsNullOrWhiteSpace(r.Address) ? r.Name : r.Address);
        return Recipients.RefusalForItem(
            draft.RecipientsComplete ? recipients : recipients.Append(null), operation + " (the saved draft)", allowMarkedNames: true);
    }

    /// <summary>The hub's StoreID, read off the profile's stores; null when the hub is not among them.</summary>
    private string? HubStoreId(IOutlookSession session)
    {
        ArgumentNullException.ThrowIfNull(session);
        return session.GetStoreDetails()
            .FirstOrDefault(d => string.Equals(d.DisplayName, HubStoreDisplayName, StringComparison.OrdinalIgnoreCase))?.StoreId;
    }

    /// <summary>
    /// The decision of <see cref="RefusalForItem"/> over what was read. It reads nothing itself, so T1 can drive it.
    /// </summary>
    public string? RefusalForReading(
        string? storeDisplayName,
        string? subject,
        string? senderAddress,
        IEnumerable<string?> recipientAddresses,
        string operation,
        bool addressesMail)
    {
        if (!string.Equals(storeDisplayName, HubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            return Refused + ": '" + operation + "' was handed an item in a store that is not the hub (it is in '"
                + (storeDisplayName ?? "(unknown)") + "'). On the Exchange VM only the test account may be written.";
        }

        if (!CarriesTagAndMarker(subject))
        {
            return Refused + ": '" + operation + "' was handed a hub item whose subject does not carry both "
                + LiveOutlookTestMailer.SubjectTag + " and this run's marker " + RunMarker + " (the subject is not shown). "
                + "A run touches only what it made itself.";
        }

        if (!addressesMail)
        {
            return null;
        }

        List<string?> addresses = new() { senderAddress };
        addresses.AddRange(recipientAddresses ?? Array.Empty<string?>());
        return Recipients.RefusalForItem(addresses, operation);
    }

    // ---------------------------------------------------------------- contacts

    /// <summary>The fields of a contact or a contact group that may carry the tag and the marker, together in one of them.</summary>
    private static readonly string[] ContactTexts = { "FullName", "Suffix", "CompanyName", ContactFields.GroupName, "Body" };

    /// <summary>
    /// The days Outlook makes an appointment of. In whose calendar is not measured, and the default mailbox here is a
    /// real one.
    /// </summary>
    private static readonly string[] ContactDays = { "Birthday", "Anniversary" };

    /// <summary>
    /// The refusal for touching the contact <paramref name="entryId"/>, or null: it must be in the hub, be this run's and
    /// have no birthday or anniversary, as it is and as <paramref name="changes"/> would leave it. A contact that does
    /// not open is let through, and one that cannot be read for any other reason is refused, as
    /// <see cref="RefusalForItem"/> does.
    /// </summary>
    public string? RefusalForContactItem(
        IOutlookSession session, string entryId, string? storeId, IReadOnlyDictionary<string, string>? changes, string operation)
    {
        ArgumentNullException.ThrowIfNull(session);
        ComContact? contact = Read(
            session, storeId, (string? store, out string? why) => session.TryReadContact(entryId, store, out why), out string? error);
        if (contact == null)
        {
            return RefusalForUnread(error, "a contact", operation);
        }

        IReadOnlyDictionary<string, string> values = ContactValues(contact.Values, contact.Unread);
        string? storeName = contact.Folder?.StoreDisplayName;
        return RefusalForContact(storeName, values, operation)
            ?? (changes == null ? null : RefusalForContact(storeName, AfterChange(values, changes), operation));
    }

    /// <summary>The decision over a contact's mailbox and values. It reads nothing itself, so T1 can drive it.</summary>
    public string? RefusalForContact(string? storeDisplayName, IReadOnlyDictionary<string, string> values, string operation)
    {
        ArgumentNullException.ThrowIfNull(values);
        if (!string.Equals(storeDisplayName, HubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            return Refused + ": '" + operation + "' would write a contact in a store that is not the hub (it is in '"
                + (storeDisplayName ?? "(unknown)") + "'). On the Exchange VM only the test account may be written.";
        }

        if (!ContactTexts.Any(name => values.TryGetValue(name, out string? text) && CarriesTagAndMarker(LiveOutlookTestMailer.FirstLine(text))))
        {
            return Refused + ": '" + operation + "' would write a contact without both " + LiveOutlookTestMailer.SubjectTag
                + " and this run's marker " + RunMarker + " in its name, its company or the first line of its notes (nothing of it is shown).";
        }

        return ContactDays.Any(name => values.TryGetValue(name, out string? day) && !string.IsNullOrEmpty(day))
            ? Refused + ": '" + operation + "' would write a contact with a birthday or an anniversary, and Outlook may put that day in the "
                + "calendar of the default mailbox, which is a real one here."
            : null;
    }

    /// <summary>A contact's values by name in any case; a field Outlook did not give counts as filled with something unknown.</summary>
    public static IReadOnlyDictionary<string, string> ContactValues(IEnumerable<KeyValuePair<string, string>> values, IEnumerable<string> unread)
    {
        Dictionary<string, string> all = new(StringComparer.OrdinalIgnoreCase);
        foreach (KeyValuePair<string, string> value in values)
        {
            all[value.Key] = value.Value;
        }

        foreach (string name in unread)
        {
            all[name] = "(not read)";
        }

        return all;
    }

    /// <summary>
    /// The values a change leaves a contact with, as far as the check needs them. Outlook takes a new full name apart and
    /// puts a new part into the full name, so of the two the one that was not set is no longer counted on.
    /// </summary>
    public static IReadOnlyDictionary<string, string> AfterChange(
        IReadOnlyDictionary<string, string> values, IReadOnlyDictionary<string, string> changes)
    {
        Dictionary<string, string> after = new(values, StringComparer.OrdinalIgnoreCase);
        HashSet<string> set = new(changes.Keys, StringComparer.OrdinalIgnoreCase);
        if (set.Contains("FullName"))
        {
            after.Remove("Suffix");
        }
        else if (set.Overlaps(new[] { "Title", "FirstName", "MiddleName", "LastName", "Suffix" }))
        {
            after.Remove("FullName");
        }

        foreach (KeyValuePair<string, string> change in changes)
        {
            after[change.Key] = change.Value;
        }

        return after;
    }
}

/// <summary>
/// The product's <see cref="IOutlookSession"/>, with every write it can make on the Exchange VM's test account checked
/// first. A draft must be addressed to the hub and nobody else, carry the tag and the run's marker, and come from the
/// hub's account. A reply or a reply-all answers only this run's own mail from the hub to the hub. An update, a discard,
/// a move or a display touches only this run's own items, and a move goes only to a folder of the hub. A send goes only when
/// every recipient, read off the draft itself the moment before, is the hub. A contact is written only in the hub, with the tag
/// and the marker and without a birthday or an anniversary. Every read passes straight through. A refusal throws
/// <see cref="InvalidOperationException"/> before the write.
/// <para>
/// <see cref="LiveMailServices"/> puts it in place, and that is where the live fixtures get their
/// <see cref="MailService"/>, so no in-process test reaches the product without it on that machine.
/// </para>
/// </summary>
public sealed class LiveGuardedOutlookSession : IOutlookSession
{
    private readonly IOutlookSession _inner;
    private readonly LiveRunItemCheck _check;

    /// <summary>Wraps <paramref name="inner"/>.</summary>
    public LiveGuardedOutlookSession(IOutlookSession inner, LiveRunItemCheck check)
    {
        _inner = inner ?? throw new ArgumentNullException(nameof(inner));
        _check = check ?? throw new ArgumentNullException(nameof(check));
    }

    private static void Refuse(string? refusal)
    {
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }

    private void RefuseRecipients(string operation, params IEnumerable<string>?[] fields)
    {
        Refuse(_check.Recipients.RefusalFor(fields.Where(f => f != null).SelectMany(f => f!).Select(s => (string?)s), operation));
    }

    private void RefuseItem(string entryIdHex, string? storeId, string operation, bool addressesMail)
    {
        Refuse(_check.RefusalForItem(_inner, entryIdHex, storeId, operation, addressesMail));
    }

    /// <summary>
    /// Refuses unless the folder is the hub's: it is opened first, only to read, and its store must have the hub's
    /// display name.
    /// </summary>
    private void RefuseFolderOutsideTheHub(string folderEntryId, string rule)
    {
        ComFolderDetail? folder = _inner.TryDescribeFolder(folderEntryId, out string? describeError);
        if (folder == null || !string.Equals(folder.StoreDisplayName, _check.HubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            Refuse(LiveRunItemCheck.Refused + ": " + rule + " "
                + (folder == null ? "could not be opened (" + (describeError ?? "no error") + ")" : "is in '" + folder.StoreDisplayName + "'") + ".");
        }
    }

    private void RefuseContact(string entryIdHex, string? storeId, IReadOnlyDictionary<string, string>? changes, string operation)
    {
        Refuse(_check.RefusalForContactItem(_inner, entryIdHex, storeId, changes, operation));
    }

    private const string ContactFolderRule = "a contact may be written only in the hub, and the folder";

    private const string MoveFolderRule = "a mail may be moved only to a folder of the hub, and the folder";

    // ---------------------------------------------------------------- reads: straight through

    /// <inheritdoc/>
    public string GetProfileName() => _inner.GetProfileName();

    /// <inheritdoc/>
    public IReadOnlyList<ComAccountInfo> GetAccounts() => _inner.GetAccounts();

    /// <inheritdoc/>
    public IReadOnlyList<ComStoreDetail> GetStoreDetails() => _inner.GetStoreDetails();

    /// <inheritdoc/>
    public ComFolderTree ListFolders(string? storeEntryId, int absoluteWalkCap) => _inner.ListFolders(storeEntryId, absoluteWalkCap);

    /// <inheritdoc/>
    public ComFolderDetail? TryDescribeFolder(string folderEntryId, out string? error) => _inner.TryDescribeFolder(folderEntryId, out error);

    /// <inheritdoc/>
    public ComFolderDetail? TryCreateFolder(string parentFolderEntryId, string name, out string? error)
    {
        RefuseFolderOutsideTheHub(parentFolderEntryId, "create_folder may make a folder only in the hub, and the parent");
        return _inner.TryCreateFolder(parentFolderEntryId, name, out error);
    }

    /// <inheritdoc/>
    public ComFolderPathList ListFolderPaths(string storeDisplayName, string? storeEntryId, int absoluteWalkCap)
        => _inner.ListFolderPaths(storeDisplayName, storeEntryId, absoluteWalkCap);

    /// <inheritdoc/>
    public ComSweepResult SweepFoldersNewerThan(
        DateTime sinceUtc,
        int perFolderCap,
        bool includeBodies,
        SweptStore? onlyStore,
        bool includeSubfolders = true,
        IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc = null,
        int timeBudgetMs = 0,
        string? folderEntryId = null,
        IReadOnlyCollection<string>? leaveOut = null)
        => _inner.SweepFoldersNewerThan(sinceUtc, perFolderCap, includeBodies, onlyStore, includeSubfolders, perStoreSinceUtc, timeBudgetMs, folderEntryId, leaveOut);

    /// <inheritdoc/>
    public ComItemDetail? TryReadItem(string entryIdHex, string? storeId, bool includeHeaders, bool includeBody, out string? error, bool includeHtml = false)
        => _inner.TryReadItem(entryIdHex, storeId, includeHeaders, includeBody, out error, includeHtml);

    /// <inheritdoc/>
    public ComConversation? TryGetConversationItems(string entryIdHex, string? storeId, int maxItems, out string? error)
        => _inner.TryGetConversationItems(entryIdHex, storeId, maxItems, out error);

    /// <inheritdoc/>
    public IReadOnlyList<ComAttachmentInfo> SnapshotAttachmentsById(string entryId, string? storeId, out bool complete) =>
        _inner.SnapshotAttachmentsById(entryId, storeId, out complete);

    /// <inheritdoc/>
    public string? TrySaveAttachment(
        string entryIdHex,
        string? storeId,
        int attachmentIndex,
        string? targetDirectory,
        out long sizeBytes,
        out string? leftPath,
        out string? error)
        => _inner.TrySaveAttachment(entryIdHex, storeId, attachmentIndex, targetDirectory, out sizeBytes, out leftPath, out error);

    /// <inheritdoc/>
    public ComOpenResult? TryOpenItem(string entryIdHex, string? storeId, out string? error)
        => _inner.TryOpenItem(entryIdHex, storeId, out error);

    /// <inheritdoc/>
    public IReadOnlyList<ComMailCandidate> FindMails(
        string storeDisplayName, string? storeEntryId, IReadOnlyList<string> folderPath, ComMailMarks asked, out string? error)
        => _inner.FindMails(storeDisplayName, storeEntryId, folderPath, asked, out error);

    /// <inheritdoc/>
    public ComExplorerState? TryGotoFolder(string? folderEntryId, string? storeEntryId, out string? error)
        => _inner.TryGotoFolder(folderEntryId, storeEntryId, out error);

    /// <inheritdoc/>
    public ComExplorerState? TryShowSearchResults(string query, int olSearchScope, string? folderEntryId, string? storeEntryId, out string? error)
        => _inner.TryShowSearchResults(query, olSearchScope, folderEntryId, storeEntryId, out error);

    /// <inheritdoc/>
    public ComDraftInfo? TryGetMailInfo(string entryIdHex, string? storeId, out string? error) => _inner.TryGetMailInfo(entryIdHex, storeId, out error);

    /// <inheritdoc/>
    public ComArchiveFolderInfo? TryResolveArchiveFolder(string storeDisplayName, out string? error) => _inner.TryResolveArchiveFolder(storeDisplayName, out error);

    /// <inheritdoc/>
    public ComSendableDraftState? TryGetSendableDraftState(string entryIdHex, string? storeId, out string? error)
        => _inner.TryGetSendableDraftState(entryIdHex, storeId, out error);

    /// <inheritdoc/>
    public ComConnectionModes ReadConnectionModes() => _inner.ReadConnectionModes();

    /// <inheritdoc />
    public int CountStores() => _inner.CountStores();

    /// <inheritdoc/>
    public ComFolderCounts CountFolders(
        string storeEntryId, int? storePosition, string? folderEntryId, bool includeSubfolders, int maxFolders, bool untilMail, int timeBudgetMs)
        => _inner.CountFolders(storeEntryId, storePosition, folderEntryId, includeSubfolders, maxFolders, untilMail, timeBudgetMs);

    /// <inheritdoc/>
    public IReadOnlyList<ComFolderCounts?> CountMailboxes(IReadOnlyList<ComMailboxToCount> mailboxes, int maxFolders, int timeLimitMs)
        => _inner.CountMailboxes(mailboxes, maxFolders, timeLimitMs);

    public IReadOnlyList<ComServerFolders> CountFoldersOnServer(IReadOnlyList<ComMailboxToCount> mailboxes, int timeLimitMs)
        => _inner.CountFoldersOnServer(mailboxes, timeLimitMs);

    /// <inheritdoc/>
    public ComFolderRows ReadFolderRows(string folderEntryId, string? storeEntryId, int skipRows)
        => _inner.ReadFolderRows(folderEntryId, storeEntryId, skipRows);

    /// <inheritdoc/>
    public IReadOnlyList<ComMailBrief> ReadDrafts(
        string folderEntryId, string storeEntryId, string storeName, string? folderPath, IReadOnlyList<string> entryIds)
        => _inner.ReadDrafts(folderEntryId, storeEntryId, storeName, folderPath, entryIds);

    /// <inheritdoc/>
    public ComContactFolders ListContactFolders(string? storeEntryId) => _inner.ListContactFolders(storeEntryId);

    /// <inheritdoc/>
    public ComContactFolder? TryDescribeContactFolder(string folderEntryId, out string? error)
        => _inner.TryDescribeContactFolder(folderEntryId, out error);

    /// <inheritdoc/>
    public ComContactRows ReadContactRows(string folderEntryId, string? storeEntryId, int skipRows)
        => _inner.ReadContactRows(folderEntryId, storeEntryId, skipRows);

    /// <inheritdoc/>
    public ComContact? TryReadContact(string entryIdHex, string? storeId, out string? error)
        => _inner.TryReadContact(entryIdHex, storeId, out error);

    // ---------------------------------------------------------------- writes: checked first

    /// <inheritdoc/>
    public ComContactCopy? TryCopyContact(string entryIdHex, string? storeId, string directory, string name, out string? error)
    {
        RefuseContact(entryIdHex, storeId, null, "copy a contact");
        return _inner.TryCopyContact(entryIdHex, storeId, directory, name, out error);
    }

    /// <inheritdoc/>
    public ComContact? TryCreateContact(string folderEntryId, IReadOnlyDictionary<string, string> values, out string? savedEntryId, out string? error)
    {
        RefuseFolderOutsideTheHub(folderEntryId, ContactFolderRule);
        Refuse(_check.RefusalForContact(
            _check.HubStoreDisplayName, LiveRunItemCheck.ContactValues(values, Array.Empty<string>()), "create a contact"));
        return _inner.TryCreateContact(folderEntryId, values, out savedEntryId, out error);
    }

    /// <inheritdoc/>
    public ComContact? TryChangeContact(
        string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, IReadOnlyDictionary<string, string> values, out string? error)
    {
        RefuseContact(entryIdHex, storeId, values, "change a contact");
        return _inner.TryChangeContact(entryIdHex, storeId, expectedModifiedUtc, values, out error);
    }

    /// <inheritdoc/>
    public ComContact? TryMoveContact(
        string entryIdHex, string? storeId, DateTime? expectedModifiedUtc, string? targetFolderEntryId, out string? savedEntryId, out string? error,
        bool withDays = false)
    {
        RefuseContact(entryIdHex, storeId, null, "move a contact");
        if (targetFolderEntryId != null)
        {
            RefuseFolderOutsideTheHub(targetFolderEntryId, ContactFolderRule);
        }

        return _inner.TryMoveContact(entryIdHex, storeId, expectedModifiedUtc, targetFolderEntryId, out savedEntryId, out error, withDays);
    }

    /// <inheritdoc/>
    public ComContact? TryRestoreContact(string messageFile, string folderEntryId, out string? savedEntryId, out string? error)
    {
        // The file is a copy this session made, and it copies this run's own contacts alone.
        RefuseFolderOutsideTheHub(folderEntryId, ContactFolderRule);
        return _inner.TryRestoreContact(messageFile, folderEntryId, out savedEntryId, out error);
    }

    /// <inheritdoc/>
    public ComOpenResult? TryDisplayItem(string entryIdHex, string? storeId, out string? error)
    {
        // Opening an item marks it read: a change to the item, so only this run's own.
        RefuseItem(entryIdHex, storeId, "open_in_outlook", addressesMail: false);
        return _inner.TryDisplayItem(entryIdHex, storeId, out error);
    }

    /// <inheritdoc/>
    public ComArchiveFolderInfo? TryResolveOrCreateArchiveFolder(
        string storeDisplayName, string? storeEntryId, out string? createdFolderPath, out string? error)
    {
        if (!string.Equals(storeDisplayName, _check.HubStoreDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            Refuse(LiveRunItemCheck.Refused + ": the archive folder may be resolved or created only in the hub, not in '" + storeDisplayName + "'.");
        }

        return _inner.TryResolveOrCreateArchiveFolder(storeDisplayName, storeEntryId, out createdFolderPath, out error);
    }

    /// <inheritdoc/>
    public ComMoveItemResult? TryMoveItemToFolder(
        string entryIdHex, string? storeId, string targetFolderEntryId, out string? error, bool anyClass = false)
    {
        RefuseItem(entryIdHex, storeId, "move_mail", addressesMail: false);
        RefuseFolderOutsideTheHub(targetFolderEntryId, MoveFolderRule);
        return _inner.TryMoveItemToFolder(entryIdHex, storeId, targetFolderEntryId, out error, anyClass);
    }

    /// <inheritdoc/>
    public ComDraftCreateResult? TryCreateNewDraft(
        string accountSmtpAddress,
        IReadOnlyList<string> toRecipients,
        string subject,
        ComDraftBody body,
        bool display,
        ComSignatureOverride? signatureOverride,
        ComDraftOptions? options,
        out string? savedDraftEntryId,
        out string? error)
    {
        if (!_check.Recipients.IsAllowed(accountSmtpAddress))
        {
            Refuse(RecipientAllowlist.Refused + ": new_draft from the account '" + accountSmtpAddress + "' - on this machine a draft is made "
                + "only in the hub's own account.");
        }

        RefuseRecipients("new_draft", toRecipients, options?.CcRecipients, options?.BccRecipients);
        Refuse(_check.RefusalForNewSubject(subject, "new_draft"));
        return _inner.TryCreateNewDraft(accountSmtpAddress, toRecipients, subject, body, display, signatureOverride, options, out savedDraftEntryId, out error);
    }

    /// <inheritdoc/>
    public ComDraftCreateResult? TryCreateDerivedDraft(
        string sourceEntryIdHex,
        string? sourceStoreId,
        ComDerivedDraftKind kind,
        IReadOnlyList<string> toRecipients,
        ComDraftBody body,
        bool display,
        ComSignatureOverride? signatureOverride,
        ComDraftOptions? options,
        out string? savedDraftEntryId,
        out string? error)
    {
        string operation = kind switch
        {
            ComDerivedDraftKind.Reply => "reply_draft",
            ComDerivedDraftKind.ReplyAll => "replyall_draft",
            _ => "forward_draft",
        };

        // A reply goes to the source's sender, a reply-all to its sender and recipients. The source decides who gets the
        // mail, so it must be this run's own, from the hub to the hub.
        RefuseItem(sourceEntryIdHex, sourceStoreId, operation, addressesMail: kind != ComDerivedDraftKind.Forward);
        RefuseRecipients(operation, toRecipients, options?.CcRecipients, options?.BccRecipients);
        if (options?.SubjectOverride != null)
        {
            Refuse(_check.RefusalForNewSubject(options.SubjectOverride, operation));
        }

        ComDraftCreateResult? created = _inner.TryCreateDerivedDraft(
            sourceEntryIdHex, sourceStoreId, kind, toRecipients, body, display, signatureOverride, options, out savedDraftEntryId, out error);

        // The rule is about the draft, not the arguments.
        if (savedDraftEntryId != null)
        {
            Refuse(_check.RefusalForSavedDraft(_inner, savedDraftEntryId, operation));
        }

        return created;
    }

    /// <inheritdoc/>
    public ComDraftUpdateResult? TryUpdateDraft(
        string entryIdHex,
        string? storeId,
        ComDraftBody? body,
        string? subject,
        IReadOnlyList<string>? toRecipients,
        IReadOnlyList<string>? ccRecipients,
        IReadOnlyList<string>? bccRecipients,
        int? importance,
        bool? requestReadReceipt,
        ComSignatureOverride? signatureOverride,
        IReadOnlyList<string> attachmentsToAdd,
        IReadOnlyList<string> attachmentsToRemove,
        ComDraftUpdateResume? resume,
        bool display,
        out string? error)
    {
        RefuseItem(entryIdHex, storeId, "update_draft", addressesMail: false);
        RefuseRecipients("update_draft", toRecipients, ccRecipients, bccRecipients);
        if (subject != null)
        {
            Refuse(_check.RefusalForNewSubject(subject, "update_draft"));
        }

        return _inner.TryUpdateDraft(
            entryIdHex, storeId, body, subject, toRecipients, ccRecipients, bccRecipients, importance, requestReadReceipt,
            signatureOverride, attachmentsToAdd, attachmentsToRemove, resume, display, out error);
    }

    /// <inheritdoc/>
    public ComDraftDiscardResult? TryDiscardDraft(string entryIdHex, string? storeId, out string? error)
    {
        RefuseItem(entryIdHex, storeId, "discard_draft", addressesMail: false);
        return _inner.TryDiscardDraft(entryIdHex, storeId, out error);
    }

    /// <inheritdoc/>
    public bool TrySaveOpenDraft(string entryIdHex, string? storeId, out string? error)
    {
        RefuseItem(entryIdHex, storeId, "send", addressesMail: false);
        return _inner.TrySaveOpenDraft(entryIdHex, storeId, out error);
    }

    /// <inheritdoc/>
    public ComSendResult? TrySendDraft(string entryIdHex, string? storeId, string expectedContentHash, string? sentOnBehalfOfName, out string? error)
    {
        // The draft as it is now, the moment before it goes.
        Refuse(_check.RefusalForSend(_inner, entryIdHex, storeId, "send"));
        if (sentOnBehalfOfName != null && !_check.Recipients.IsAllowed(sentOnBehalfOfName))
        {
            Refuse(RecipientAllowlist.Refused + ": send on behalf of '" + sentOnBehalfOfName + "' - on this machine mail goes from the hub alone.");
        }

        return _inner.TrySendDraft(entryIdHex, storeId, expectedContentHash, sentOnBehalfOfName, out error);
    }
}

/// <summary>
/// An <see cref="IComGateway"/> whose every operation runs on a <see cref="LiveGuardedOutlookSession"/>. The connection,
/// its loss and the diagnostics are the inner gateway's.
/// </summary>
public sealed class LiveGuardedGateway : IComGateway
{
    private readonly IComGateway _inner;
    private readonly LiveRunItemCheck _check;

    /// <summary>Wraps <paramref name="inner"/>.</summary>
    public LiveGuardedGateway(IComGateway inner, LiveRunItemCheck check)
    {
        _inner = inner ?? throw new ArgumentNullException(nameof(inner));
        _check = check ?? throw new ArgumentNullException(nameof(check));
    }

    /// <inheritdoc/>
    public event Action? OutlookGone
    {
        add => _inner.OutlookGone += value;
        remove => _inner.OutlookGone -= value;
    }

    /// <inheritdoc/>
    public bool IsConnected => _inner.IsConnected;

    /// <inheritdoc/>
    public bool? ProbeConnected() => _inner.ProbeConnected();

    /// <inheritdoc/>
    public T Run<T>(Func<IOutlookSession, T> operation)
    {
        ArgumentNullException.ThrowIfNull(operation);
        return _inner.Run(session => operation(new LiveGuardedOutlookSession(session, _check)));
    }

    /// <inheritdoc/>
    public T Run<T>(Func<IOutlookSession, T> operation, ComSessionRecovery recovery)
    {
        ArgumentNullException.ThrowIfNull(operation);
        return _inner.Run(session => operation(new LiveGuardedOutlookSession(session, _check)), recovery);
    }

    /// <inheritdoc/>
    public T Run<T>(Func<IOutlookSession, T> operation, int budgetMilliseconds, bool allowConnectFloor = false)
    {
        ArgumentNullException.ThrowIfNull(operation);
        return _inner.Run(session => operation(new LiveGuardedOutlookSession(session, _check)), budgetMilliseconds, allowConnectFloor);
    }

    /// <inheritdoc/>
    public ComHostDiagnostics GetDiagnostics() => _inner.GetDiagnostics();

    /// <inheritdoc/>
    public void Dispose() => _inner.Dispose();
}

/// <summary>
/// Where every live test gets its <see cref="MailService"/>: the product's own, over a
/// <see cref="LiveGuardedGateway"/> where <see cref="LiveRunItemCheck.Current"/> has a check (the Exchange VM with its
/// test account), and as the product makes it everywhere else. T1.LiveTestsWriteThroughTheGuardTests refuses a live test
/// that makes its own.
/// </summary>
public static class LiveMailServices
{
    /// <summary>The default service, guarded on a machine that has a check.</summary>
    /// <param name="index">An index client of the test's own, or null for the product's.</param>
    public static MailService CreateDefault(IIndexClient? index = null)
    {
        LiveRunItemCheck? check = LiveRunItemCheck.Current;
        ComGateway outlook = new ComGateway(allowStartingOutlook: true);
        return new MailService(check == null ? outlook : new LiveGuardedGateway(outlook, check), null, index);
    }

    /// <summary>
    /// <paramref name="session"/> itself, or the guard over it on a machine that has a check: for a test that writes through a
    /// session it opened itself.
    /// </summary>
    public static IOutlookSession Guarded(IOutlookSession session)
    {
        return LiveRunItemCheck.Current is { } check ? new LiveGuardedOutlookSession(session, check) : session;
    }
}
