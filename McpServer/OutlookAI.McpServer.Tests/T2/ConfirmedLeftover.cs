// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One item with the live-tier tag that is purged from a store's Deleted Items, chosen by its EntryID and its subject, both
/// exactly (mailbox-safety rule 2: a list of EntryIDs and a tag match).
/// <para>
/// The EntryID is kept as its SHA-256, so that the repository names no item of a real mailbox. The subject is test data that
/// the live tier wrote itself, and starts with <see cref="LiveOutlookTestMailer.SubjectTag"/>. Nothing is chosen by a
/// pattern of subjects: the filter on the tag only limits which rows are read, and <see cref="IsTheItem"/> judges each of
/// them.
/// </para>
/// <para>
/// The item has to be purged from Deleted Items, and opened afresh from that folder's table: when an item is moved there, a
/// <c>Delete()</c> on the copy that the move hands back returns without an error and purges nothing. After the purge the
/// item is out of its owner's sight, and Exchange keeps it in the hidden Recoverable Items folder for its retention period.
/// Then it has to read back gone, with one item fewer in Deleted Items (<see cref="DeletedItemsPurge.ReadsGone"/>).
/// </para>
/// </summary>
public sealed class ConfirmedLeftover
{
    private ConfirmedLeftover(string decision, int defaultFolderId, string subject, string entryIdSha256)
    {
        Decision = decision;
        DefaultFolderId = defaultFolderId;
        Subject = subject;
        EntryIdSha256 = entryIdSha256;
    }

    /// <summary>The number of Deleted Items in <c>OlDefaultFolders</c>: the one folder an item is purged from.</summary>
    public const int DeletedItemsFolderId = 3;

    /// <summary>
    /// Q138's leftover, sent 2026-07-26 by a live run on the maintainer's workstation, found in the bystander's Sent
    /// Items by the Exchange VM's read-only count on 2026-10-03, and confirmed there by the maintainer on 2026-11-18
    /// by its 70-byte EntryID (SHA-256 e9c3c7c43ba9...). Run 10 moved it to Deleted Items that day, where it answers
    /// with another 70-byte EntryID, read on 2026-12-15 under his answer to Q219 of that day, (a): an agent reads the
    /// message's new ID, tries the purge on a test item in the test account first, then purges this one. This is that
    /// id's SHA-256.
    /// </summary>
    public static ConfirmedLeftover Q138 { get; } = Create(
        "Q138",
        defaultFolderId: DeletedItemsFolderId,
        subject: "[OutlookAI-McpTest] d3994a2ad25309442 d39 move seed",
        entryIdSha256: "fea3c0de1d2e709084c989ee41fbc26db47fc452f88104f2023482f4e13442e7");

    /// <summary>A name for it, for logs and messages.</summary>
    public string Decision { get; }

    /// <summary>The number of its folder in <c>OlDefaultFolders</c>: always Deleted Items, 3.</summary>
    public int DefaultFolderId { get; }

    /// <summary>Its subject, exactly.</summary>
    public string Subject { get; }

    /// <summary>The SHA-256 of its EntryID in upper-case hex (<see cref="HashEntryId"/>), itself in lower-case hex.</summary>
    public string EntryIdSha256 { get; }

    /// <summary>
    /// Names an item. Refused unless the subject starts with the live-tier tag, because an item without it is not test data,
    /// the hash is a SHA-256 in lower-case hex, and the folder is Deleted Items.
    /// </summary>
    public static ConfirmedLeftover Create(string decision, int defaultFolderId, string subject, string entryIdSha256)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(decision);
        ArgumentNullException.ThrowIfNull(subject);
        ArgumentNullException.ThrowIfNull(entryIdSha256);
        if (defaultFolderId != DeletedItemsFolderId)
        {
            throw new ArgumentException("A confirmed leftover is pinned in Deleted Items (" + DeletedItemsFolderId.ToString(CultureInfo.InvariantCulture)
                + "), the one folder it is purged from; folder " + defaultFolderId.ToString(CultureInfo.InvariantCulture) + " is refused.", nameof(defaultFolderId));
        }

        if (!subject.StartsWith(LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal))
        {
            throw new ArgumentException("A confirmed leftover's subject must start with " + LiveOutlookTestMailer.SubjectTag
                + ": an item without the tag is not test data, and nothing but test data is ever removed.", nameof(subject));
        }

        if (entryIdSha256.Length != 64 || entryIdSha256.Any(c => !(c is (>= '0' and <= '9') or (>= 'a' and <= 'f'))))
        {
            throw new ArgumentException("The EntryID's pin must be a SHA-256 in lower-case hex.", nameof(entryIdSha256));
        }

        return new ConfirmedLeftover(decision, defaultFolderId, subject, entryIdSha256);
    }

    /// <summary>
    /// The SHA-256, in lower-case hex, of an EntryID's hex, trimmed and in upper case as Outlook gives it. A value that is
    /// no hex gets a hash too, which then matches nothing.
    /// </summary>
    public static string HashEntryId(string entryIdHex)
    {
        ArgumentNullException.ThrowIfNull(entryIdHex);
        byte[] digest = SHA256.HashData(Encoding.ASCII.GetBytes(entryIdHex.Trim().ToUpperInvariant()));
        return Convert.ToHexString(digest).ToLowerInvariant();
    }

    /// <summary>True only for this item: its EntryID's hash and its subject, compared character by character.</summary>
    public bool IsTheItem(string? entryIdHex, string? subject)
    {
        return !string.IsNullOrWhiteSpace(entryIdHex)
            && subject != null
            && subject.StartsWith(LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal)
            && string.Equals(subject, Subject, StringComparison.Ordinal)
            && string.Equals(HashEntryId(entryIdHex), EntryIdSha256, StringComparison.Ordinal);
    }

    /// <summary>
    /// Looks for this item among a folder's tagged rows. One match is <see cref="ConfirmedLeftoverOutcome.Found"/>, none is
    /// <see cref="ConfirmedLeftoverOutcome.NotPresent"/>. More than one cannot happen, because an EntryID names one item;
    /// that is <see cref="ConfirmedLeftoverOutcome.Ambiguous"/>, and then nothing is removed. Every other row is only
    /// counted.
    /// </summary>
    public ConfirmedLeftoverSelection Select(IEnumerable<(string? EntryId, string? Subject)> taggedRows)
    {
        ArgumentNullException.ThrowIfNull(taggedRows);
        List<string> matches = new();
        int others = 0;
        foreach ((string? entryId, string? subject) in taggedRows)
        {
            if (IsTheItem(entryId, subject))
            {
                matches.Add(entryId!.Trim());
            }
            else
            {
                others++;
            }
        }

        ConfirmedLeftoverOutcome outcome = matches.Count switch
        {
            0 => ConfirmedLeftoverOutcome.NotPresent,
            1 => ConfirmedLeftoverOutcome.Found,
            _ => ConfirmedLeftoverOutcome.Ambiguous,
        };
        return new ConfirmedLeftoverSelection(outcome, matches.Count == 1 ? matches[0] : null, others);
    }

    /// <summary>
    /// Whether this run may remove it from <paramref name="store"/> at all: only on the Exchange VM's
    /// test-account profile, whose write allowlist grants the hub alone; only when the settings declare exactly
    /// one bystander and <paramref name="store"/> is that one; and never the hub. Null when it may.
    /// </summary>
    public string? RefusalFor(LiveMachineProfile profile, IReadOnlyList<string> bystanders, string hub, string store)
    {
        ArgumentNullException.ThrowIfNull(bystanders);
        string prefix = "REFUSING to remove " + Decision + "'s confirmed leftover: ";
        if (profile != LiveMachineProfile.ExchangeTestAccount)
        {
            return prefix + "the machine's profile is " + profile + ", and only the Exchange VM's "
                + LiveMachineProfile.ExchangeTestAccount + " profile ever removes it.";
        }

        if (bystanders.Count != 1)
        {
            return prefix + "the settings declare " + bystanders.Count.ToString(CultureInfo.InvariantCulture)
                + " bystander(s), and it lives in the one bystander of the Exchange VM.";
        }

        if (string.IsNullOrWhiteSpace(store) || !string.Equals(store, bystanders[0], StringComparison.OrdinalIgnoreCase))
        {
            return prefix + "'" + store + "' is not the declared bystander.";
        }

        if (string.Equals(store, hub, StringComparison.OrdinalIgnoreCase))
        {
            return prefix + "'" + store + "' is the hub, which a bystander never is.";
        }

        return null;
    }

    /// <summary>One line for a log: its name, the folder, the subject and the first twelve characters of the hash.</summary>
    public string Describe()
    {
        return Decision + "'s confirmed leftover - default folder " + DefaultFolderId.ToString(CultureInfo.InvariantCulture)
            + ", subject '" + Subject + "', EntryID SHA-256 " + EntryIdSha256[..12] + "...";
    }
}

/// <summary>What <see cref="ConfirmedLeftover.Select"/> found in a folder.</summary>
public enum ConfirmedLeftoverOutcome
{
    /// <summary>No row is the item.</summary>
    NotPresent = 0,

    /// <summary>Exactly one row is the item.</summary>
    Found = 1,

    /// <summary>More than one row matched, which one EntryID cannot do: nothing is removed.</summary>
    Ambiguous = 2,
}

/// <summary>A folder's reading: the outcome, the item's EntryID when found, and how many other tagged rows there were.</summary>
/// <param name="Outcome">Whether the item is there, once.</param>
/// <param name="EntryId">Its EntryID when <see cref="ConfirmedLeftoverOutcome.Found"/>, otherwise null.</param>
/// <param name="OtherTagged">Tagged rows that are not the item: read, never touched.</param>
public sealed record ConfirmedLeftoverSelection(ConfirmedLeftoverOutcome Outcome, string? EntryId, int OtherTagged);

/// <summary>
/// What a purge from a store's Deleted Items did, without anything of an item's content
/// (<see cref="LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems"/>).
/// </summary>
/// <param name="Present">True when exactly one row of Deleted Items was the item before the purge.</param>
/// <param name="Purged">True when this call deleted it there.</param>
/// <param name="Gone">Whether it reads back gone (<see cref="ReadsGone"/>).</param>
/// <param name="OtherTagged">Tagged rows of Deleted Items that are not the item, counted at the end: read, never touched.</param>
/// <param name="RowsWithSubjectAfter">Rows of Deleted Items with the item's subject, counted at the end.</param>
/// <param name="ItemsBefore">How many items Deleted Items held just before the delete; -1 when nothing was purged.</param>
/// <param name="ItemsAfter">How many after it; -1 when nothing was purged.</param>
public sealed record DeletedItemsPurge(bool Present, bool Purged, bool Gone, int OtherTagged, int RowsWithSubjectAfter, int ItemsBefore, int ItemsAfter)
{
    /// <summary>
    /// Whether the item reads back gone: no row of Deleted Items is the item or has its subject. After a purge the folder
    /// also has to hold exactly one item fewer, so that the delete took that item and nothing else.
    /// </summary>
    public static bool ReadsGone(bool purged, ConfirmedLeftoverOutcome after, int rowsWithSubjectAfter, int itemsBefore, int itemsAfter)
    {
        bool noRow = after == ConfirmedLeftoverOutcome.NotPresent && rowsWithSubjectAfter == 0;
        return purged ? noRow && itemsBefore >= 1 && itemsAfter == itemsBefore - 1 : noRow;
    }

    /// <summary>One line for a test's output.</summary>
    public string Describe(ConfirmedLeftover pin)
    {
        ArgumentNullException.ThrowIfNull(pin);
        string what = Purged ? "purged from Deleted Items" : Present ? "found in Deleted Items, not purged" : "not in Deleted Items - nothing purged";
        string counts = Purged
            ? ", Deleted Items " + ItemsBefore.ToString(CultureInfo.InvariantCulture) + " -> " + ItemsAfter.ToString(CultureInfo.InvariantCulture) + " item(s)"
            : string.Empty;
        return pin.Describe() + ": " + what + "; read back: gone=" + Gone + ", other tagged rows there="
            + OtherTagged.ToString(CultureInfo.InvariantCulture) + ", rows with its subject="
            + RowsWithSubjectAfter.ToString(CultureInfo.InvariantCulture) + counts + ".";
    }
}

/// <summary>
/// What <see cref="LiveOutlookTestMailer.MoveTaggedItemToDeletedItems"/> did with an item of the run. The test compares the
/// ids and never prints them.
/// </summary>
/// <param name="MovedEntryId">The EntryID of the copy that the move handed back.</param>
/// <param name="EntryIdsInDeletedItems">
/// The long-term EntryIDs of the rows of Deleted Items with the item's subject, read afresh after the move, and after the
/// <c>Delete()</c> on the moved copy when that was asked for.
/// </param>
public sealed record DeletedItemsMove(string? MovedEntryId, IReadOnlyList<string?> EntryIdsInDeletedItems);

/// <summary>
/// The confirmed removals that this process made, by store and by the id under which the census knows each item; recorded
/// once the item reads back gone. The count tripwire (<see cref="StoreCountTripwire.Evaluate"/>) notes that such an item
/// left its folder, and does not fail on it, when the census found it tagged. Every other item that leaves fails the run.
/// What the read-only stores held before the run goes down by it too (<see cref="LiveArtifactBaseline.AdjustedFor"/>).
/// </summary>
public static class ConfirmedRemovals
{
    private static readonly object Gate = new();
    private static readonly List<ConfirmedRemoval> Removed = new();

    /// <summary>The removals so far, oldest first.</summary>
    public static IReadOnlyList<ConfirmedRemoval> Current
    {
        get
        {
            lock (Gate)
            {
                return Removed.ToList();
            }
        }
    }

    /// <summary>Records one removal, after the item was read back gone.</summary>
    internal static void Record(ConfirmedRemoval removal)
    {
        ArgumentNullException.ThrowIfNull(removal);
        lock (Gate)
        {
            Removed.Add(removal);
        }
    }
}

/// <summary>One confirmed removal: the store, and the id under which the count tripwire's census knows the item.</summary>
/// <param name="Store">The store's display name, as the settings have it.</param>
/// <param name="EntryId">
/// The EntryID that the folder's table gave the item in this Outlook session. In a cached Exchange mailbox that is a
/// short-term id, and not the long-term one whose hash chose the item.
/// </param>
public sealed record ConfirmedRemoval(string Store, string EntryId);
