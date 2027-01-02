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
public sealed class PinnedItem
{
    private PinnedItem(string name, int defaultFolderId, string subject, string entryIdSha256)
    {
        Name = name;
        DefaultFolderId = defaultFolderId;
        Subject = subject;
        EntryIdSha256 = entryIdSha256;
    }

    /// <summary>The number of Deleted Items in <c>OlDefaultFolders</c>: the one folder an item is purged from.</summary>
    public const int DeletedItemsFolderId = 3;

    /// <summary>A name for it, for logs and messages.</summary>
    public string Name { get; }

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
    public static PinnedItem Create(string name, int defaultFolderId, string subject, string entryIdSha256)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(subject);
        ArgumentNullException.ThrowIfNull(entryIdSha256);
        if (defaultFolderId != DeletedItemsFolderId)
        {
            throw new ArgumentException("An item is pinned in Deleted Items (" + DeletedItemsFolderId.ToString(CultureInfo.InvariantCulture)
                + "), the one folder an item is purged from; folder " + defaultFolderId.ToString(CultureInfo.InvariantCulture) + " is refused.", nameof(defaultFolderId));
        }

        if (!subject.StartsWith(LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal))
        {
            throw new ArgumentException("The subject of a pinned item must start with " + LiveOutlookTestMailer.SubjectTag
                + ": an item without the tag is not test data, and nothing but test data is ever removed.", nameof(subject));
        }

        if (entryIdSha256.Length != 64 || entryIdSha256.Any(c => !(c is (>= '0' and <= '9') or (>= 'a' and <= 'f'))))
        {
            throw new ArgumentException("The EntryID's pin must be a SHA-256 in lower-case hex.", nameof(entryIdSha256));
        }

        return new PinnedItem(name, defaultFolderId, subject, entryIdSha256);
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
    /// Looks for this item among a folder's tagged rows. One match is <see cref="PinnedItemOutcome.Found"/>, none is
    /// <see cref="PinnedItemOutcome.NotPresent"/>. More than one cannot happen, because an EntryID names one item;
    /// that is <see cref="PinnedItemOutcome.Ambiguous"/>, and then nothing is removed. Every other row is only
    /// counted.
    /// </summary>
    public PinnedItemSelection Select(IEnumerable<(string? EntryId, string? Subject)> taggedRows)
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

        PinnedItemOutcome outcome = matches.Count switch
        {
            0 => PinnedItemOutcome.NotPresent,
            1 => PinnedItemOutcome.Found,
            _ => PinnedItemOutcome.Ambiguous,
        };
        return new PinnedItemSelection(outcome, matches.Count == 1 ? matches[0] : null, others);
    }

    /// <summary>One line for a log: its name, the folder, the subject and the first twelve characters of the hash.</summary>
    public string Describe()
    {
        return Name + " - default folder " + DefaultFolderId.ToString(CultureInfo.InvariantCulture)
            + ", subject '" + Subject + "', EntryID SHA-256 " + EntryIdSha256[..12] + "...";
    }
}

/// <summary>What <see cref="PinnedItem.Select"/> found in a folder.</summary>
public enum PinnedItemOutcome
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
/// <param name="EntryId">Its EntryID when <see cref="PinnedItemOutcome.Found"/>, otherwise null.</param>
/// <param name="OtherTagged">Tagged rows that are not the item: read, never touched.</param>
public sealed record PinnedItemSelection(PinnedItemOutcome Outcome, string? EntryId, int OtherTagged);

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
    public static bool ReadsGone(bool purged, PinnedItemOutcome after, int rowsWithSubjectAfter, int itemsBefore, int itemsAfter)
    {
        bool noRow = after == PinnedItemOutcome.NotPresent && rowsWithSubjectAfter == 0;
        return purged ? noRow && itemsBefore >= 1 && itemsAfter == itemsBefore - 1 : noRow;
    }

    /// <summary>One line for a test's output.</summary>
    public string Describe(PinnedItem pin)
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
