// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whom a test may address on a machine whose mail reaches the internet: the hub's own address and nobody else. That machine is the
/// Exchange VM, which writes in its own test account.
/// <para>
/// Every other test machine is offline, and its mail ends in a mail sink on the machine itself. The Exchange VM's mail goes out
/// through Exchange Online, so one mistyped address, one reply-all to a real mail or one forward with the wrong <c>to</c> would
/// mail a person. So every address a test hands to Outlook is checked here first: To, Cc and Bcc of a new draft, a reply, a
/// forward or an update, and every recipient a draft holds when it is sent. Anything but the hub's own address refuses the
/// operation before anything is saved or sent.
/// </para>
/// <para>
/// It is asked in three places: by <see cref="LiveOutlookTestMailer"/> before it sends the hub a mail, by
/// <see cref="LiveGuardedOutlookSession"/> for every draft and send of the product in this process, and by
/// <see cref="StdioHubOnlyGate"/>, the tests' MCP client, before every tool call that can write.
/// </para>
/// </summary>
public sealed class RecipientAllowlist
{
    /// <summary>The phrase every refusal carries, to search a run's log for.</summary>
    public const string Refused = "RECIPIENT REFUSED";

    private readonly HashSet<string> _allowed;

    /// <summary>
    /// This run's marker. An entry without '@' that holds it is a name that a test meant to resolve to nobody, because no
    /// address book has it. Null to allow none.
    /// </summary>
    private readonly string? _unresolvableMarker;

    /// <summary>Makes the allowlist of the addresses a test may write to, normally the hub's alone.</summary>
    /// <param name="allowedAddresses">Each must be an address, with '@'; compared without regard to case.</param>
    /// <param name="unresolvableMarker">
    /// When given (12 characters or more), an entry without '@' that holds it is allowed too: a name Outlook resolves to
    /// nobody. A draft with one cannot be sent, because the check before sending refuses a recipient without an address
    /// (<see cref="RefusalForItem(IEnumerable{string?}, string)"/>).
    /// </param>
    public RecipientAllowlist(IEnumerable<string> allowedAddresses, string? unresolvableMarker = null)
    {
        _unresolvableMarker = string.IsNullOrWhiteSpace(unresolvableMarker) || unresolvableMarker.Trim().Length < 12
            ? null
            : unresolvableMarker.Trim();
        ArgumentNullException.ThrowIfNull(allowedAddresses);
        _allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string address in allowedAddresses)
        {
            string trimmed = (address ?? string.Empty).Trim();
            if (trimmed.Length == 0 || !trimmed.Contains('@', StringComparison.Ordinal) || trimmed.IndexOfAny(Separators) >= 0)
            {
                throw new ArgumentException(
                    "A recipient allowlist holds plain addresses; '" + address + "' is not one.", nameof(allowedAddresses));
            }

            _allowed.Add(trimmed);
        }

        if (_allowed.Count == 0)
        {
            throw new ArgumentException("A recipient allowlist with no address would refuse every draft; name the hub.", nameof(allowedAddresses));
        }
    }

    /// <summary>The addresses a test may write to.</summary>
    public IReadOnlyCollection<string> Allowed => _allowed;

    private static readonly char[] Separators = { ';', ',' };

    /// <summary>
    /// The entries of one recipient field as Outlook and the MCP tools take it, separated by ';' or ',', each reduced to its
    /// address (<see cref="AddressOf"/>). Empty ones are left out.
    /// </summary>
    public static IReadOnlyList<string> Split(string? recipients)
    {
        if (string.IsNullOrWhiteSpace(recipients))
        {
            return Array.Empty<string>();
        }

        List<string> entries = new();
        foreach (string part in recipients.Split(Separators))
        {
            string address = AddressOf(part);
            if (address.Length > 0)
            {
                entries.Add(address);
            }
        }

        return entries;
    }

    /// <summary>
    /// The address in one entry: what stands between '&lt;' and '&gt;' in <c>Name &lt;address&gt;</c>, else the entry itself,
    /// without an <c>smtp:</c> in front. No address book is asked: a display name is no address, and refusing it is the safe
    /// answer.
    /// </summary>
    public static string AddressOf(string? entry)
    {
        string text = (entry ?? string.Empty).Trim();
        int open = text.LastIndexOf('<');
        int close = text.LastIndexOf('>');
        if (open >= 0 && close > open)
        {
            text = text.Substring(open + 1, close - open - 1).Trim();
        }

        if (text.StartsWith("smtp:", StringComparison.OrdinalIgnoreCase))
        {
            text = text.Substring(5).Trim();
        }

        return text;
    }

    /// <summary>
    /// True when a test may write to <paramref name="address"/>: an allowed address; a plus address of one
    /// (<c>local+anything@domain</c>), which Exchange delivers to the same mailbox or returns to its sender, and to nobody
    /// else; or, when this allowlist was given a marker, a name without '@' that holds it.
    /// </summary>
    public bool IsAllowed(string? address)
    {
        string reduced = AddressOf(address);
        if (reduced.Length == 0)
        {
            return false;
        }

        if (_allowed.Contains(reduced) || IsPlusAddressOfAllowed(reduced))
        {
            return true;
        }

        return _unresolvableMarker != null
            && !reduced.Contains('@', StringComparison.Ordinal)
            && reduced.Contains(_unresolvableMarker, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>True when <paramref name="address"/> is <c>local+tag@domain</c> of an allowed <c>local@domain</c>.</summary>
    private bool IsPlusAddressOfAllowed(string address)
    {
        int at = address.LastIndexOf('@');
        int plus = address.IndexOf('+', StringComparison.Ordinal);
        if (at <= 0 || plus <= 0 || plus > at || address.IndexOf('@') != at)
        {
            return false;
        }

        string unplussed = address.Substring(0, plus) + address.Substring(at);
        return _allowed.Contains(unplussed);
    }

    /// <summary>
    /// An address for a test that needs another one than the hub's, for a Cc or a Bcc: the hub's own plus address
    /// <c>local+tag@domain</c>. Every address in the allowlist is the hub's, so the first one is taken.
    /// </summary>
    public string PlusAddress(string tag)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(tag);
        string hub = _allowed.First();
        int at = hub.LastIndexOf('@');
        return hub.Substring(0, at) + "+" + tag + hub.Substring(at);
    }

    /// <summary>
    /// The refusal for the recipient fields that a test gave, or null when a test may write to every entry. It names the refused
    /// entries, which are the test's own strings.
    /// </summary>
    /// <param name="recipientFields">The To, Cc and Bcc fields of one operation, in any order; null for one that is absent.</param>
    /// <param name="operation">What was about to happen, for the message.</param>
    public string? RefusalFor(IEnumerable<string?> recipientFields, string operation)
    {
        ArgumentNullException.ThrowIfNull(recipientFields);
        List<string> refused = new();
        foreach (string? field in recipientFields)
        {
            foreach (string entry in Split(field))
            {
                if (!IsAllowed(entry))
                {
                    refused.Add(entry);
                }
            }
        }

        if (refused.Count == 0)
        {
            return null;
        }

        return Refused + ": '" + operation + "' would address " + string.Join(", ", refused.Select(r => "'" + r + "'"))
            + ". On this machine mail reaches the internet, and a test may address only "
            + string.Join(", ", _allowed.Select(a => "'" + a + "'")) + " - the hub itself (Q110; "
            + "Docs/live-tier-on-the-vm.md section 4.4). Address the hub; never widen this list.";
    }

    /// <summary>
    /// The refusal for the recipients an item holds - a draft before it is sent, or a mail before a reply to all copies them -
    /// or null when a test may write to every one. They can be a real person's, so the refusal counts them and names none. An
    /// address that could not be read is refused like a stranger's.
    /// </summary>
    /// <param name="itemRecipientAddresses">Each recipient's address as read; null or blank when unreadable.</param>
    /// <param name="operation">What was about to happen, for the message.</param>
    public string? RefusalForItem(IEnumerable<string?> itemRecipientAddresses, string operation)
    {
        return RefusalForItem(itemRecipientAddresses, operation, allowMarkedNames: false);
    }

    /// <summary>
    /// As <see cref="RefusalForItem(IEnumerable{string?}, string)"/>. With <paramref name="allowMarkedNames"/> it also accepts
    /// a name without an address that holds the run's marker, on a draft only: the check before sending refuses it, so such a
    /// draft never leaves.
    /// </summary>
    public string? RefusalForItem(IEnumerable<string?> itemRecipientAddresses, string operation, bool allowMarkedNames)
    {
        ArgumentNullException.ThrowIfNull(itemRecipientAddresses);
        int total = 0;
        int strangers = 0;
        int unreadable = 0;
        foreach (string? address in itemRecipientAddresses)
        {
            total++;
            string reduced = AddressOf(address);
            if (allowMarkedNames && reduced.Length > 0 && !reduced.Contains('@', StringComparison.Ordinal) && IsAllowed(reduced))
            {
                continue;
            }

            if (reduced.Length == 0 || !reduced.Contains('@', StringComparison.Ordinal))
            {
                // A name that Outlook resolved to nobody. This check cannot vouch for it.
                unreadable++;
            }
            else if (!IsAllowed(reduced))
            {
                strangers++;
            }
        }

        if (strangers == 0 && unreadable == 0)
        {
            return null;
        }

        return Refused + ": '" + operation + "' - the item holds " + total + " recipient(s), " + strangers
            + " of them not the hub and " + unreadable + " whose address could not be read (not shown: an item's "
            + "recipients may be a real correspondent's). On this machine mail reaches the internet, and a test may "
            + "address only the hub itself (Q110).";
    }

    /// <summary>Throws <see cref="InvalidOperationException"/> with <see cref="RefusalFor"/>'s message, or returns.</summary>
    public void Assert(IEnumerable<string?> recipientFields, string operation)
    {
        string? refusal = RefusalFor(recipientFields, operation);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }
}

/// <summary>
/// The <see cref="RecipientAllowlist"/> of this machine, from its live-test settings. Only the Exchange VM's test account has one
/// (<see cref="LiveWriteAccess.ArmsRecipientAllowlist"/>); everywhere else it is null, and mail cannot leave the machine.
/// </summary>
public static class LiveRecipientGuard
{
    private static readonly Lazy<RecipientAllowlist?> CurrentAllowlist = new(
        () => For(LiveTestSettings.Load()), LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>This process's allowlist, or null when this machine has none.</summary>
    public static RecipientAllowlist? Current => CurrentAllowlist.Value;

    /// <summary>The allowlist that <paramref name="settings"/> ask for, or null.</summary>
    public static RecipientAllowlist? For(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return LiveWriteAccess.ArmsRecipientAllowlist(settings.MachineProfile)
            ? new RecipientAllowlist(new[] { settings.TestHubStoreDisplayName }, LiveRunMarker.Current)
            : null;
    }

    /// <summary>
    /// An address for a test that needs another one than the hub's: with an allowlist, the hub's plus address with
    /// <paramref name="tag"/>; without one, <c>tag@example.invalid</c>, a domain that exists nowhere.
    /// </summary>
    public static string AddressFor(string tag)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(tag);
        RecipientAllowlist? armed = Current;
        return armed == null ? tag + "@example.invalid" : armed.PlusAddress(tag);
    }

    /// <summary>Throws when this machine has an allowlist and a field addresses anyone but the hub.</summary>
    public static void Assert(IEnumerable<string?> recipientFields, string operation)
    {
        Current?.Assert(recipientFields, operation);
    }
}
