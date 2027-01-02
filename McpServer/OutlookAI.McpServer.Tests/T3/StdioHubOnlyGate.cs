// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What the test client may send on the Exchange VM's test account (<see cref="StdioWritePosture.WritableHubOnly"/>), where a
/// real mailbox stands beside it. The server writes through an Outlook session of its own, which neither
/// <see cref="StoreWriteAllowlist"/> nor <see cref="LiveGuardedOutlookSession"/> in the test's process sees, so every call of a
/// tool that can write is judged here before it is sent:
/// <list type="bullet">
/// <item><b>Addresses</b>: every <c>to</c>, <c>cc</c> and <c>bcc</c> is the hub's own address, and so is the <c>account</c> of a
/// new draft (<see cref="RecipientAllowlist"/>).</item>
/// <item><b>Subjects</b>: a subject that the call gives carries the tag and this run's marker.</item>
/// <item><b>Targets</b>: the mail that a call names is this run's own, in the hub: a hit that a result of this client showed there
/// with the tag and the marker, or an EntryID under which the product's own reader, in this process, finds such a mail. A reply
/// or a reply to all goes to the hub alone: by an EntryID the sender and every recipient are judged
/// (<see cref="LiveRunItemCheck"/>), by a hit its sender, where the index has one. A send names an EntryID, so that all its
/// recipients can be read. A move goes to a folder of the hub.</item>
/// <item><b>Signatures</b>: <c>manage_signature</c> is refused, whatever it would do: the Office LTSC 2024 there can copy a
/// signature or a default into the mailbox, where no cleanup removes it. <c>list_signatures</c> only reads.</item>
/// <item><b>Contacts</b>: <c>change_contacts</c> goes through when every entry is this run's own by
/// <see cref="LiveRunItemCheck.RefusalForContact"/>: a new contact in a folder of the hub, or one that this client read with
/// <c>read_contacts</c> since it last changed it. <c>undo_contact_changes</c> goes through for changes that this client made.
/// What cannot be told is refused.</item>
/// <item>A tool that this gate does not know is refused. The tools that show a folder or a search, and <c>save_attachment</c>,
/// name no mail to write to and go through.</item>
/// </list>
/// </summary>
public sealed class StdioHubOnlyGate : IDisposable
{
    private static readonly Regex HitId = new("^h[0-9]+$", RegexOptions.CultureInvariant);
    private static readonly Regex EntryIdHex = new("^[0-9A-Fa-f]{40,}$", RegexOptions.CultureInvariant);

    private readonly LiveRunItemCheck _check;
    private readonly Func<string, string, bool, string?>? _entryIdRefusal;
    private readonly Func<string, string?>? _folderStore;
    private readonly Dictionary<string, SeenHit> _hits = new(StringComparer.Ordinal);
    private readonly Dictionary<string, SeenContact> _contacts = new(StringComparer.Ordinal);
    private readonly HashSet<string> _contactRuns = new(StringComparer.Ordinal);
    private readonly object _gate = new();
    private OutlookComSession? _session;

    /// <summary>A gate for one client.</summary>
    /// <param name="check">This run's item check.</param>
    /// <param name="entryIdRefusal">
    /// Judges an EntryID: (entryId, operation, addressesMail), to a refusal or null. Without it the product's own session in this
    /// process reads the mail; T1 gives a stand-in.
    /// </param>
    /// <param name="folderStore">
    /// The mailbox that a folder is in, by its EntryID in hex, or null when the folder cannot be opened. Without it the product's
    /// own session in this process reads it; T1 gives a stand-in.
    /// </param>
    public StdioHubOnlyGate(LiveRunItemCheck check, Func<string, string, bool, string?>? entryIdRefusal = null, Func<string, string?>? folderStore = null)
    {
        _check = check ?? throw new ArgumentNullException(nameof(check));
        _entryIdRefusal = entryIdRefusal;
        _folderStore = folderStore;
    }

    /// <summary>The words that every refusal of this gate starts with.</summary>
    public const string Refused = "HUB-ONLY GATE REFUSED";

    /// <summary>The hub's address, the only one that a write may come from and go to.</summary>
    public string Hub => _check.HubStoreDisplayName;

    private sealed record SeenHit(string? Subject, string? Store, string? FromAddress);

    private sealed record SeenContact(string? Store, IReadOnlyDictionary<string, string> Values);

    /// <summary>
    /// Keeps what an answer named, by which a later write is judged: every hit with its subject and mailbox, every contact that
    /// was given whole, and the run of changes that it was the answer of. Never throws.
    /// </summary>
    public void Observe(JsonElement payload)
    {
        lock (_gate)
        {
            Walk(payload, 0);
            if (payload.ValueKind == JsonValueKind.Object && payload.TryGetProperty("entries", out _) && StringOf(payload, "run") is { } run)
            {
                _contactRuns.Add(run);
            }
        }
    }

    private void Walk(JsonElement element, int depth)
    {
        if (depth > 12)
        {
            return;
        }

        if (element.ValueKind == JsonValueKind.Array)
        {
            foreach (JsonElement child in element.EnumerateArray())
            {
                Walk(child, depth + 1);
            }

            return;
        }

        if (element.ValueKind != JsonValueKind.Object)
        {
            return;
        }

        if (element.TryGetProperty("id", out JsonElement id) && id.ValueKind == JsonValueKind.String && HitId.IsMatch(id.GetString()!))
        {
            _hits[id.GetString()!] = new SeenHit(StringOf(element, "subject"), StringOf(element, "store"), StringOf(element, "fromAddress"));
        }

        // A contact given whole: read_contacts names its mailbox beside its fields, and list_contacts does not.
        if (StringOf(element, "id") is { } contact && StringOf(element, "store") is { } store && element.TryGetProperty("fields", out JsonElement fields))
        {
            _contacts[contact] = new SeenContact(
                store, LiveRunItemCheck.ContactValues(TextsOf(fields), StringArrayArgument(element, "notRead").OfType<string>()));
        }

        foreach (JsonProperty property in element.EnumerateObject())
        {
            if (property.Value.ValueKind is JsonValueKind.Object or JsonValueKind.Array)
            {
                Walk(property.Value, depth + 1);
            }
        }
    }

    private static string? StringOf(JsonElement element, string name)
    {
        return element.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.String ? value.GetString() : null;
    }

    /// <summary>The refusal for one <c>tools/call</c> of <paramref name="tool"/>, or null to send it.</summary>
    public string? RefusalFor(string? tool, JsonElement arguments)
    {
        switch (tool)
        {
            case "search":
            case "thread":
            case "read":
            case "list_accounts":
            case "list_folders":
            case "list_signatures":
            case "outlook_health":
            case "audit_log":
            case "goto_folder":
            case "show_search_results":
            case "save_attachment":
            case "find_folder":
            case "wait_for_result":
            case "list_contacts":
            case "read_contacts":
                return null;

            case "change_contacts":
                return ContactChangesRefusal(tool, arguments);

            case "undo_contact_changes":
                return ContactUndoRefusal(tool, StringArgument(arguments, "run"));

            case "create_folder":
                return FolderParentRefusal(tool, StringArgument(arguments, "parent_id"));

            case "manage_signature":
                return Refused + ": manage_signature on the Exchange VM's test account - a signature written here may "
                    + "roam into the mailbox, where no sweep removes it. Tests that write signatures declare Requires=" + LiveRunFilters.LocalSignatures
                    + ", which this VM's filter leaves out.";

            case "fix_search":
                // The first call too, which only looks: nothing in the second one tells this gate that it acts.
                return Refused + ": fix_search moves whatever mail Windows cannot read, which is not this run's own, or changes a setting or a "
                    + "service of this machine. A test of a repair on this account needs a judgement of its own here.";

            case "new_draft":
                return First(
                    AccountRefusal(arguments),
                    RecipientRefusal(tool, arguments, "to", "cc", "bcc"),
                    _check.RefusalForNewSubject(StringArgument(arguments, "subject"), tool));

            case "reply_draft":
            case "replyall_draft":
                return First(
                    TargetRefusal(tool, StringArgument(arguments, "id"), addressesMail: true),
                    RecipientRefusal(tool, arguments, "cc", "bcc"),
                    SubjectOverrideRefusal(tool, arguments));

            case "forward_draft":
                return First(
                    TargetRefusal(tool, StringArgument(arguments, "id"), addressesMail: false),
                    RecipientRefusal(tool, arguments, "to", "cc", "bcc"),
                    SubjectOverrideRefusal(tool, arguments));

            case "update_draft":
                return First(
                    TargetRefusal(tool, StringArgument(arguments, "id"), addressesMail: false),
                    RecipientRefusal(tool, arguments, "to", "cc", "bcc"),
                    SubjectOverrideRefusal(tool, arguments));

            case "discard_draft":
            case "open_in_outlook":
                return TargetRefusal(tool, StringArgument(arguments, "id"), addressesMail: false);

            case "send":
                return TargetRefusal(tool, StringArgument(arguments, "id"), addressesMail: true);

            case "move_mail":
                return MailsRefusal(tool, arguments) ?? MoveFolderRefusal(tool, StringArgument(arguments, "folder_id"));

            case "archive_mail":
                return MailsRefusal(tool, arguments);

            default:
                return Refused + ": '" + (tool ?? "(no tool name)") + "' is not a tool this gate knows, and on the Exchange VM's "
                    + "test account a tool nobody has judged is refused like a write to real mail.";
        }
    }

    /// <summary>
    /// The refusal for the first entry that is not this run's own, or null. Each is judged by what the entries before it leave. A
    /// contact that was let through is forgotten, so another call for it needs it read again.
    /// </summary>
    private string? ContactChangesRefusal(string tool, JsonElement arguments)
    {
        if (arguments.ValueKind != JsonValueKind.Object || !arguments.TryGetProperty("changes", out JsonElement changes) || changes.ValueKind != JsonValueKind.Array)
        {
            return Refused + ": '" + tool + "' without a list of changes, so nothing here can say what it writes.";
        }

        lock (_gate)
        {
            Dictionary<string, SeenContact> touched = new(StringComparer.Ordinal);
            foreach (JsonElement entry in changes.EnumerateArray())
            {
                string? refusal = ContactEntryRefusal(tool, entry, touched);
                if (refusal != null)
                {
                    return refusal;
                }
            }

            foreach (string id in touched.Keys)
            {
                _contacts.Remove(id);
            }

            return null;
        }
    }

    private string? ContactEntryRefusal(string tool, JsonElement entry, Dictionary<string, SeenContact> touched)
    {
        string? action = StringArgument(entry, "action");
        IReadOnlyDictionary<string, string> fields = LiveRunItemCheck.ContactValues(
            entry.ValueKind == JsonValueKind.Object && entry.TryGetProperty("fields", out JsonElement set) ? TextsOf(set) : TextsOf(default),
            Array.Empty<string>());
        if (action == "create")
        {
            return ContactFolderRefusal(tool, StringArgument(entry, "folder_id"))
                ?? _check.RefusalForContact(_check.HubStoreDisplayName, fields, tool);
        }

        if (action is not ("change" or "move" or "delete"))
        {
            return Refused + ": '" + tool + "' with an action this gate does not know.";
        }

        string? id = StringArgument(entry, "id");
        if (id == null || (!touched.TryGetValue(id, out SeenContact? contact) && !_contacts.TryGetValue(id, out contact)))
        {
            return Refused + ": '" + tool + "' names a contact this client has not read with read_contacts since it last changed it, so "
                + "nothing here can say it is this run's own.";
        }

        SeenContact after = action == "change" ? contact with { Values = LiveRunItemCheck.AfterChange(contact.Values, fields) } : contact;
        touched[id] = after;
        return _check.RefusalForContact(contact.Store, contact.Values, tool)
            ?? _check.RefusalForContact(after.Store, after.Values, tool)
            ?? (action == "move" ? ContactFolderRefusal(tool, StringArgument(entry, "folder_id")) : null);
    }

    private string? ContactFolderRefusal(string tool, string? folderId)
    {
        string? store = OutlookAI.Core.Mapi.OutlookIds.TryDecodeFolderId(folderId, "folder_id", out string entryIdHex, out _)
            ? (_folderStore ?? DescribeThroughTheProduct)(entryIdHex)
            : null;
        return string.Equals(store, _check.HubStoreDisplayName, StringComparison.OrdinalIgnoreCase)
            ? null
            : Refused + ": '" + tool + "' writes a contact only in the hub, and the folder named " + (store == null ? "could not be opened." : "is in '" + store + "'.");
    }

    /// <summary>
    /// Without a run the tool only lists. Every run that this client was given went through this gate, so undoing it touches this
    /// run's own contacts alone. What was read of them before no longer holds.
    /// </summary>
    private string? ContactUndoRefusal(string tool, string? run)
    {
        lock (_gate)
        {
            if (run == null)
            {
                return null;
            }

            if (!_contactRuns.Contains(run))
            {
                return Refused + ": '" + tool + "' names a run of changes this client was not given, so nothing here can say whose contacts it touches.";
            }

            _contacts.Clear();
            return null;
        }
    }

    /// <summary>The fields of a contact as the product keeps them: a list is one text, and yes is <c>true</c>.</summary>
    private static IEnumerable<KeyValuePair<string, string>> TextsOf(JsonElement fields)
    {
        if (fields.ValueKind != JsonValueKind.Object)
        {
            yield break;
        }

        foreach (JsonProperty field in fields.EnumerateObject())
        {
            yield return new KeyValuePair<string, string>(field.Name, field.Value.ValueKind switch
            {
                JsonValueKind.String => field.Value.GetString()!,
                JsonValueKind.Array => string.Join(ContactFields.ListSeparator, field.Value.EnumerateArray().Select(v => v.ToString())),
                _ => field.Value.ToString(),
            });
        }
    }

    private static string? First(params string?[] refusals)
    {
        return refusals.FirstOrDefault(r => r != null);
    }

    private string? AccountRefusal(JsonElement arguments)
    {
        string? account = StringArgument(arguments, "account");
        return _check.Recipients.IsAllowed(account)
            ? null
            : RecipientAllowlist.Refused + ": new_draft from the account '" + account + "' - on this machine a draft is made only in "
                + "the hub's own account.";
    }

    private string? RecipientRefusal(string tool, JsonElement arguments, params string[] fields)
    {
        return _check.Recipients.RefusalFor(fields.Select(f => StringArgument(arguments, f)), tool);
    }

    private string? SubjectOverrideRefusal(string tool, JsonElement arguments)
    {
        string? subject = StringArgument(arguments, "subject");
        return subject == null ? null : _check.RefusalForNewSubject(subject, tool);
    }

    /// <summary>The refusal for the first of the call's mails that is not this run's own in the hub, or null.</summary>
    private string? MailsRefusal(string tool, JsonElement arguments)
    {
        return StringArrayArgument(arguments, "ids").Select(id => TargetRefusal(tool, id, addressesMail: false)).FirstOrDefault(r => r != null);
    }

    /// <summary>The refusal for a mail that is not this run's own in the hub, or null.</summary>
    private string? TargetRefusal(string tool, string? id, bool addressesMail)
    {
        if (string.IsNullOrWhiteSpace(id))
        {
            // The server refuses a missing id before it asks Outlook.
            return null;
        }

        if (HitId.IsMatch(id))
        {
            SeenHit? hit;
            lock (_gate)
            {
                _hits.TryGetValue(id, out hit);
            }

            if (hit == null)
            {
                return Refused + ": '" + tool + "' names the hit '" + id + "', which no search or thread result of this client "
                    + "showed - so nothing here can say it is this run's own item.";
            }

            if (tool == "send")
            {
                return Refused + ": 'send' by a hit id - on this machine a send names the draft's EntryID, so that the draft's "
                    + "own recipients can be read before it goes.";
            }

            // A hit names its sender only when the index has one. Without it, that the mail is in the hub with the tag and this
            // run's marker is enough: only this run's own helpers make such a mail, and they address nobody but the hub.
            bool judgeSender = addressesMail && !string.IsNullOrWhiteSpace(hit.FromAddress);
            return _check.RefusalForReading(
                hit.Store, hit.Subject, judgeSender ? hit.FromAddress : null, Array.Empty<string?>(), tool, judgeSender);
        }

        if (EntryIdHex.IsMatch(id))
        {
            return (_entryIdRefusal ?? ReadThroughTheProduct)(id, tool, addressesMail);
        }

        // Neither a hit id nor an EntryID: the server refuses it before it asks Outlook.
        return null;
    }

    /// <summary>
    /// create_folder makes a folder only in the hub, so the parent it names has to be there. One that cannot be read here goes
    /// through: the server reads it the same way, and then the test gets the product's own refusal.
    /// </summary>
    private string? FolderParentRefusal(string tool, string? parentId)
    {
        if (string.IsNullOrWhiteSpace(parentId) || !OutlookAI.Core.Mapi.OutlookIds.TryDecodeFolderId(parentId, "parent_id", out string entryIdHex, out _))
        {
            return null;
        }

        string? store = (_folderStore ?? DescribeThroughTheProduct)(entryIdHex);
        return store == null || string.Equals(store, _check.HubStoreDisplayName, StringComparison.OrdinalIgnoreCase)
            ? null
            : Refused + ": '" + tool + "' makes a folder only in the hub, and the parent named is in '" + store + "'.";
    }

    /// <summary>
    /// move_mail moves only to a folder of the hub: one in another mailbox, and one that cannot be opened here, is refused. The
    /// server refuses a missing or malformed ID before it asks Outlook.
    /// </summary>
    private string? MoveFolderRefusal(string tool, string? folderId)
    {
        if (!OutlookAI.Core.Mapi.OutlookIds.TryDecodeFolderId(folderId, "folder_id", out string entryIdHex, out _))
        {
            return null;
        }

        string? store = (_folderStore ?? DescribeThroughTheProduct)(entryIdHex);
        return string.Equals(store, _check.HubStoreDisplayName, StringComparison.OrdinalIgnoreCase)
            ? null
            : Refused + ": '" + tool + "' moves mail only to a folder of the hub, and the folder named "
                + (store == null ? "could not be opened." : "is in '" + store + "'.");
    }

    private string? DescribeThroughTheProduct(string folderEntryIdHex)
    {
        IOutlookSession session;
        lock (_gate)
        {
            session = _session ??= OutlookComSession.Connect(allowStartingOutlook: false);
        }

        return session.TryDescribeFolder(folderEntryIdHex, out _)?.StoreDisplayName;
    }

    /// <summary>
    /// The refusal for a mail as the product's own reader finds it. Its one session, held as long as this client, goes to the
    /// Outlook that runs and starts none.
    /// </summary>
    private string? ReadThroughTheProduct(string entryId, string tool, bool addressesMail)
    {
        IOutlookSession session;
        lock (_gate)
        {
            session = _session ??= OutlookComSession.Connect(allowStartingOutlook: false);
        }

        return tool == "send"
            ? _check.RefusalForSend(session, entryId, null, tool)
            : _check.RefusalForItem(session, entryId, null, tool, addressesMail);
    }

    private static string? StringArgument(JsonElement arguments, string name)
    {
        return arguments.ValueKind == JsonValueKind.Object && arguments.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;
    }

    private static IEnumerable<string?> StringArrayArgument(JsonElement arguments, string name)
    {
        if (arguments.ValueKind != JsonValueKind.Object || !arguments.TryGetProperty(name, out JsonElement value) || value.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<string?>();
        }

        return value.EnumerateArray().Select(e => e.ValueKind == JsonValueKind.String ? e.GetString() : null).ToList();
    }

    /// <summary>Lets go of the session, when one was opened. It never closes Outlook.</summary>
    public void Dispose()
    {
        OutlookComSession? session;
        lock (_gate)
        {
            session = _session;
            _session = null;
        }

        session?.Dispose();
    }
}
