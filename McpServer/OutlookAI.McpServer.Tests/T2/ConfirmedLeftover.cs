// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The one write the Exchange VM's bystander mailbox ever gets (Q138, Q219): the one item carrying the live-tier tag
/// that the workstation years left in it, purged after the maintainer confirmed it by its EntryID. Nothing else in
/// that mailbox is ever written - by this or by anything.
/// <para>
/// <b>What selects it: its EntryID AND its subject, both exactly</b> - AGENTS.md, Mailbox Safety rule 2, an
/// EntryID allowlist AND an ordinal tag match. The EntryID is pinned by its SHA-256, so that this public
/// repository carries no identifier of the real mailbox; the subject is test data the live tier itself once
/// wrote, pinned as it is, and starts with <see cref="LiveOutlookTestMailer.SubjectTag"/>. Nothing is chosen
/// by a subject pattern: the server-side tag restriction only narrows which rows are read, and every row is
/// judged by <see cref="IsTheItem"/>.
/// </para>
/// <para>
/// <b>Where it is, and how it goes.</b> The maintainer confirmed it in the bystander's Sent Items on 2026-11-18
/// (Q138). Run 10 of that day moved it to the same store's Deleted Items and called Delete() on the copy the move
/// handed back, which did not purge it (Docs/live-tier-on-the-vm.md section 4.4a). In Deleted Items it has another
/// EntryID, read on 2026-12-15 and pinned on his go of that day (Q219 (a)).
/// <see cref="LiveOutlookTestMailer.RemoveConfirmedLeftover"/> purges it from there: the item opened afresh from the
/// folder's own table, proven to be this item in Deleted Items, deleted - which takes it out of the owner's sight;
/// Exchange keeps it in the hidden Recoverable Items folder for its retention period - and read back gone, with
/// Deleted Items holding one item fewer (<see cref="DeletedItemsPurge.ReadsGone"/>). The same purge is tried on an
/// item of the run in the test account's Deleted Items first (T2/LiveDeletedItemsPurgeTests). Only on the Exchange
/// VM's test-account profile, only in its one declared bystander, only from Deleted Items (<see cref="RefusalFor"/>,
/// <see cref="Create"/>), and only inside the suite, whose count tripwire censuses the bystander around it.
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

    /// <summary><c>OlDefaultFolders</c>' Deleted Items: the one folder a confirmed leftover is purged from.</summary>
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

    /// <summary>The decision that confirmed it.</summary>
    public string Decision { get; }

    /// <summary>The <c>OlDefaultFolders</c> number of the folder it was confirmed in: always Deleted Items, 3.</summary>
    public int DefaultFolderId { get; }

    /// <summary>Its subject, exactly.</summary>
    public string Subject { get; }

    /// <summary>The SHA-256 of its EntryID's hex form in upper case (<see cref="HashEntryId"/>), lower-case hex.</summary>
    public string EntryIdSha256 { get; }

    /// <summary>
    /// A pin, refused unless the subject starts with the live-tier tag - an item without it is not test data -
    /// the hash is a SHA-256 in lower-case hex, and the folder is Deleted Items: the purge takes an item out of
    /// that folder alone, and a move into it is the step whose copy run 10 could not purge.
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
    /// The SHA-256 of an EntryID's hex form, trimmed and in upper case - the form Outlook hands out - as
    /// lower-case hex. A value that is not hex still hashes, and then matches nothing.
    /// </summary>
    public static string HashEntryId(string entryIdHex)
    {
        ArgumentNullException.ThrowIfNull(entryIdHex);
        byte[] digest = SHA256.HashData(Encoding.ASCII.GetBytes(entryIdHex.Trim().ToUpperInvariant()));
        return Convert.ToHexString(digest).ToLowerInvariant();
    }

    /// <summary>True only for this item: its EntryID's hash AND its subject, ordinally, tag included.</summary>
    public bool IsTheItem(string? entryIdHex, string? subject)
    {
        return !string.IsNullOrWhiteSpace(entryIdHex)
            && subject != null
            && subject.StartsWith(LiveOutlookTestMailer.SubjectTag, StringComparison.Ordinal)
            && string.Equals(subject, Subject, StringComparison.Ordinal)
            && string.Equals(HashEntryId(entryIdHex), EntryIdSha256, StringComparison.Ordinal);
    }

    /// <summary>
    /// Which of a folder's tagged rows is this item. Exactly one is <see cref="ConfirmedLeftoverOutcome.Found"/>;
    /// none is <see cref="ConfirmedLeftoverOutcome.NotPresent"/>; more than one cannot happen - an EntryID names
    /// one item - and is <see cref="ConfirmedLeftoverOutcome.Ambiguous"/>, which removes nothing. Every other
    /// row is only counted.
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

    /// <summary>One line for a log: the decision, the folder, the subject, and the hash's first twelve characters.</summary>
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

    /// <summary>More than one row matched - impossible for one EntryID, so nothing is removed.</summary>
    Ambiguous = 2,
}

/// <summary>A folder's reading: the outcome, the item's EntryID when found, and how many other tagged rows there were.</summary>
/// <param name="Outcome">Whether the item is there, once.</param>
/// <param name="EntryId">Its EntryID when <see cref="ConfirmedLeftoverOutcome.Found"/>, else null.</param>
/// <param name="OtherTagged">Tagged rows that are not the item - read, never touched.</param>
public sealed record ConfirmedLeftoverSelection(ConfirmedLeftoverOutcome Outcome, string? EntryId, int OtherTagged);

/// <summary>
/// What a purge from a store's Deleted Items did, content-free: <see cref="LiveOutlookTestMailer.RemoveConfirmedLeftover"/>
/// in the bystander, and <see cref="LiveOutlookTestMailer.PurgeTaggedItemFromDeletedItems"/> on an item of the run in the
/// test account.
/// </summary>
/// <param name="Present">True when exactly one row of Deleted Items was the pinned item before the purge.</param>
/// <param name="Purged">True when this call deleted it there.</param>
/// <param name="Gone">The read-back verdict, <see cref="ReadsGone"/>.</param>
/// <param name="OtherTagged">Tagged rows of Deleted Items that are not the item, read back at the end - read, never touched.</param>
/// <param name="RowsWithSubjectAfter">Rows of Deleted Items carrying the item's subject, read back at the end.</param>
/// <param name="ItemsBefore">Deleted Items' item count just before the delete; -1 when nothing was purged.</param>
/// <param name="ItemsAfter">Its item count after the delete; -1 when nothing was purged.</param>
public sealed record DeletedItemsPurge(bool Present, bool Purged, bool Gone, int OtherTagged, int RowsWithSubjectAfter, int ItemsBefore, int ItemsAfter)
{
    /// <summary>
    /// Whether the item reads back gone: no row of Deleted Items is the item or carries its subject - and, after a
    /// purge, the folder holds exactly one item fewer, so that the delete took that one item out and left no copy of
    /// it there. Pure.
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
/// What <see cref="LiveOutlookTestMailer.MoveTaggedItemToDeletedItems"/> did with an item of the run, content-free but for
/// the ids, which the test compares and never prints.
/// </summary>
/// <param name="MovedEntryId">The EntryID of the copy the move handed back.</param>
/// <param name="EntryIdsInDeletedItems">
/// The long-term EntryIDs of the rows of Deleted Items carrying the item's subject, read afresh after the move - and
/// after the Delete() on the moved copy, when that was asked for.
/// </param>
public sealed record DeletedItemsMove(string? MovedEntryId, IReadOnlyList<string?> EntryIdsInDeletedItems);

/// <summary>
/// The confirmed removals this process made, by store and the id the census knows each item by - written by
/// <see cref="LiveOutlookTestMailer.RemoveConfirmedLeftover"/> alone, once the item reads back gone.
/// The count tripwire reads it (<see cref="StoreCountTripwire.Evaluate"/>): such an item's departure from its
/// folder is noted, not failed, and only when the census found it TAGGED; every other departure fails exactly
/// as before. Deleted Items, where the leftover now is, is a folder the census counts and never fails a departure
/// from, so there the read-back of the purge itself is the proof (<see cref="DeletedItemsPurge.ReadsGone"/>). The
/// artifact sweep's pre-run counts of the read-only stores come down by it too
/// (<see cref="LiveArtifactBaseline.AdjustedFor"/>).
/// </summary>
public static class ConfirmedRemovals
{
    private static readonly object Gate = new();
    private static readonly List<ConfirmedRemoval> Removed = new();

    /// <summary>The removals so far, oldest first; empty in every run that made none.</summary>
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

    /// <summary>Records one removal. Only the confirmed-leftover removal calls it, after reading the item back gone.</summary>
    internal static void Record(ConfirmedRemoval removal)
    {
        ArgumentNullException.ThrowIfNull(removal);
        lock (Gate)
        {
            Removed.Add(removal);
        }
    }
}

/// <summary>One confirmed removal: the store, and the id the count tripwire's census knows the item by.</summary>
/// <param name="Store">The store's display name, as the settings name the bystander.</param>
/// <param name="EntryId">
/// The EntryID the folder's table gave the item in this Outlook session - the census's identity for it. On a cached
/// Exchange store that is a short-term id, not the long-term one the pin is checked against.
/// </param>
public sealed record ConfirmedRemoval(string Store, string EntryId);
