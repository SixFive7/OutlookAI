// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>How a corpus item is made to live in the folder the plan asked for.</summary>
public enum CorpusPlacementMethod
{
    /// <summary>Nothing worked: an item ends up wherever Outlook files it. It means "refuse".</summary>
    None = 0,

    /// <summary>
    /// Create in the target folder, save, clear MSGFLAG_UNSENT and set MSGFLAG_READ as planned through the
    /// PropertyAccessor, save again. Tried first because it is the cheapest: no move, so the item is written
    /// once.
    /// </summary>
    InPlaceWithSentFlag = 1,

    /// <summary>
    /// Create in Drafts, save, clear MSGFLAG_UNSENT, save, then <c>Move</c> to the target folder: for a store
    /// that files an item where it thinks it belongs when it is made.
    /// <para>
    /// A move gives the item a new EntryID, so the builder records the id after the move. The manifest is the
    /// teardown allowlist, and the id from before would name nothing.
    /// </para>
    /// </summary>
    DraftsThenMoveWithSentFlag = 2,

    /// <summary>
    /// Create in Drafts, save, move to the target folder, and leave the message flags alone. With both rungs
    /// the probe says whether the move or the flag places the item.
    /// </summary>
    DraftsThenMove = 3,

    /// <summary>
    /// Create in the target folder, save, and nothing else: the control rung, which records what the store does
    /// with a plain saved item.
    /// </summary>
    InPlaceOnly = 4,

    /// <summary>
    /// Create in the target folder and write PR_MESSAGE_FLAGS (MSGFLAG_UNSENT cleared, MSGFLAG_READ as planned)
    /// before the first save, then save. In no ladder: with Office LTSC 2024 its first save goes to the
    /// profile's default store all the same, so on any other store even a probe of it writes outside the
    /// target.
    /// <para>
    /// A new unsent mail item's first save is filed in the default store's Drafts, whichever store's folder
    /// made it, and every rung above makes such an item. So on a store that is not the default each of them
    /// writes into another store first, and one that fails between that save and its move leaves the item
    /// there.
    /// </para>
    /// </summary>
    InPlaceReceived = 5,

    /// <summary>
    /// Create a post item (<c>olPostItem</c>) in the target folder and save it; change its message class to
    /// <c>IPM.Note</c> and save again; re-open it by EntryID, which hands back a mail item. The one rung for a
    /// store that is not the profile's default store.
    /// <para>
    /// The object model makes a post in the sent state: it is never MSGFLAG_UNSENT, so never a draft, and it
    /// stays in the folder it is made in. The cost is cosmetic: <c>PR_ICON_INDEX</c> may still say "post". A
    /// population item's recipients and attachments go on after the conversion, and the flag write's save
    /// commits them.
    /// </para>
    /// </summary>
    PostAsNote = 6,
}

/// <summary>The outcome of one attempt to place a throwaway item in a target folder.</summary>
/// <param name="Method">Which rung this probe exercised.</param>
/// <param name="TargetFolderName">The folder the item was supposed to end up in.</param>
/// <param name="ParentIsTargetFolder">Whether the saved item's Parent is that folder, compared by folder EntryID.</param>
/// <param name="TargetFolderTableContainsIt">
/// Whether a <c>GetTable</c> on the target folder returned the item. This decides: the freshness sweep
/// reads a folder through its table, so an item the table does not carry does not exist for it.
/// </param>
/// <param name="SentFlagSet">MailItem.Sent after the write; informational.</param>
/// <param name="LandedInFolderName">Where the item ended up, so a failure says where it went.</param>
/// <param name="Error">Why the rung failed, when it did.</param>
/// <param name="TableCheckConclusive">
/// Whether the table check answered. False means the walk stopped short - the row cap was reached with
/// rows still to come, or the table could not be read - and <paramref name="TargetFolderTableContainsIt"/>
/// is then a default and not a finding. Without it, a probe in a folder that already holds tens of
/// thousands of items would read "gave up" as "absent" and refuse a placement that works.
/// </param>
/// <param name="WroteOutsideTargetStore">
/// Whether the item's first save landed in another store, read off the saved item's parent folder's
/// StoreID before anything else is done to it. A rung that does is unusable whatever it achieves after
/// that: it has written into a store no allowlist named.
/// </param>
/// <param name="TargetVisible">
/// Whether the target folder is a named descendant of the store's root folder, so that a person can see
/// it. <c>GetDefaultFolder(olFolderInbox)</c> on a PST attached with <c>AddStoreEx</c> returns the PST's
/// nameless non-IPM root: items land there, its table returns them, and Outlook shows them nowhere.
/// </param>
public sealed record CorpusPlacementProbe(
    CorpusPlacementMethod Method,
    string TargetFolderName,
    bool ParentIsTargetFolder,
    bool TargetFolderTableContainsIt,
    bool SentFlagSet,
    string? LandedInFolderName,
    string? Error,
    bool TableCheckConclusive = true,
    bool WroteOutsideTargetStore = false,
    bool TargetVisible = true);

/// <summary>What the placement probe found about the store, and every rung it ran.</summary>
/// <param name="TargetIsDefaultStore">
/// Whether the store is the profile's default store, which decides the ladder
/// (<see cref="CorpusPlacement.LadderFor"/>): only there does an unsent item's first save stay in it.
/// </param>
/// <param name="TargetFolderName">The folder probed: the store's own visible Inbox, or its stand-in.</param>
/// <param name="TargetIsStandIn">
/// Whether the store has no visible Inbox, so that the probe, and the build after it, use the stand-in
/// <see cref="CorpusFolderIds.StandInName"/>(6) under the store root. A PST attached with
/// <c>AddStoreEx</c>, like the bystander, has no Inbox and keeps none.
/// </param>
/// <param name="Probes">One result per rung run.</param>
public sealed record CorpusPlacementSurvey(
    bool TargetIsDefaultStore,
    string TargetFolderName,
    bool TargetIsStandIn,
    IReadOnlyList<CorpusPlacementProbe> Probes);

/// <summary>
/// Decides, from probe results alone, whether corpus items can be made to live where the plan puts them, and
/// refuses to build a corpus that could not be measured.
/// <para>
/// An item made with <c>Items.Add</c> and <c>Save()</c> is an unsent message (MSGFLAG_UNSENT), and Outlook
/// files unsent messages as drafts whatever folder they were added to. The freshness sweep covers Inbox, Sent
/// Items, Deleted Items and Junk Email and not Drafts, so a corpus that ends there exists in full and cannot be
/// measured.
/// </para>
/// <para>
/// Placement is probed and decided apart from the dates (<see cref="CorpusDateFidelity"/>), although both write
/// through the PropertyAccessor: a decision about dates must not change where items live.
/// </para>
/// </summary>
public static class CorpusPlacement
{
    /// <summary>
    /// The rungs for the profile's default store, the measurement corpus's case, cheapest first. The builder
    /// takes the first that fully verifies. An unsent item's first save stays in this store, so none of these
    /// writes into another one.
    /// </summary>
    public static readonly CorpusPlacementMethod[] Ladder =
    {
        CorpusPlacementMethod.InPlaceWithSentFlag,
        CorpusPlacementMethod.DraftsThenMoveWithSentFlag,
        CorpusPlacementMethod.DraftsThenMove,
        CorpusPlacementMethod.InPlaceOnly,
    };

    /// <summary>
    /// The rung for any other store, the case of every fixture population:
    /// <see cref="CorpusPlacementMethod.PostAsNote"/> alone, because it is the one that keeps its first save in
    /// a store that is not the profile's default (Office LTSC 2024). Every rung of <see cref="Ladder"/>, and
    /// <see cref="CorpusPlacementMethod.InPlaceReceived"/> too, files its item in the default store's Drafts
    /// first, so a probe of it would write outside the target.
    /// </summary>
    public static readonly CorpusPlacementMethod[] NonDefaultStoreLadder =
    {
        CorpusPlacementMethod.PostAsNote,
    };

    /// <summary>
    /// The rungs a store may be probed and built with, by whether it is the profile's default store.
    /// </summary>
    public static IReadOnlyList<CorpusPlacementMethod> LadderFor(bool targetIsDefaultStore)
        => targetIsDefaultStore ? Ladder : NonDefaultStoreLadder;

    /// <summary>Whether this rung writes the message flags before the item's first save.</summary>
    public static bool WritesFlagsBeforeSave(CorpusPlacementMethod method)
        => method == CorpusPlacementMethod.InPlaceReceived;

    /// <summary>
    /// Whether this rung makes a post and converts it to a mail item
    /// (<see cref="CorpusPlacementMethod.PostAsNote"/>), so that a population item's recipients and attachments
    /// can only go on after the conversion.
    /// </summary>
    public static bool CreatesAsPost(CorpusPlacementMethod method)
        => method == CorpusPlacementMethod.PostAsNote;

    /// <summary>Whether this rung creates the item in Drafts rather than in the target folder.</summary>
    public static bool CreatesInDrafts(CorpusPlacementMethod method)
        => method is CorpusPlacementMethod.DraftsThenMoveWithSentFlag or CorpusPlacementMethod.DraftsThenMove;

    /// <summary>Whether this rung moves the item after saving it (and so changes its EntryID).</summary>
    public static bool RequiresMove(CorpusPlacementMethod method)
        => method is CorpusPlacementMethod.DraftsThenMoveWithSentFlag or CorpusPlacementMethod.DraftsThenMove;

    /// <summary>Whether this rung writes PR_MESSAGE_FLAGS to clear MSGFLAG_UNSENT.</summary>
    public static bool WritesSentFlag(CorpusPlacementMethod method)
        => method is CorpusPlacementMethod.InPlaceWithSentFlag or CorpusPlacementMethod.DraftsThenMoveWithSentFlag
            or CorpusPlacementMethod.InPlaceReceived;

    /// <summary>
    /// A rung is usable only when the item's parent is the target folder and the target folder's table returns
    /// it. Both, because an item can have the right parent and still be absent from the table the sweep reads:
    /// such a corpus looks right in Outlook and measures as empty.
    /// <para>
    /// <c>SentFlagSet</c> does not count here. An unsent item that sits in the Inbox and appears in its table
    /// can be measured.
    /// </para>
    /// </summary>
    public static bool IsUsable(CorpusPlacementProbe probe)
    {
        ArgumentNullException.ThrowIfNull(probe);
        return probe.Error == null && probe.ParentIsTargetFolder && probe.TargetFolderTableContainsIt
            && !probe.WroteOutsideTargetStore && probe.TargetVisible;
    }

    /// <summary>
    /// The rung to build with: the first in <see cref="Ladder"/> order, then
    /// <see cref="NonDefaultStoreLadder"/> order, that fully verified, or
    /// <see cref="CorpusPlacementMethod.None"/> when none did.
    /// </summary>
    public static CorpusPlacementMethod Choose(IReadOnlyCollection<CorpusPlacementProbe> probes) =>
        CorpusProbeLadder.FirstVerified(Ladder.Concat(NonDefaultStoreLadder), probes, p => p.Method, IsUsable, CorpusPlacementMethod.None);

    /// <summary>
    /// Whether the build may proceed, and what to print either way. A refusal states the consequence as a
    /// number, "0 of 40,000 items", because a description leaves room to conclude that the corpus is still of
    /// use.
    /// </summary>
    public static (bool Proceed, string Message) Decide(
        CorpusPlacementMethod chosen, int itemCount,
        IReadOnlyCollection<CorpusPlacementProbe>? probes = null, bool targetIsDefaultStore = true)
    {
        // First, because it is about where the probe itself wrote: a rung whose first save went to another
        // store has already written somewhere no allowlist named, whatever else it did.
        if (probes != null && probes.Any(p => p.WroteOutsideTargetStore))
        {
            string rungs = string.Join(", ", probes.Where(p => p.WroteOutsideTargetStore).Select(p => p.Method.ToString()));
            string outside = $"Placement: rung(s) {rungs} filed their item OUTSIDE the target store on its first save - "
                + "Outlook files a new unsent mail item in the profile's DEFAULT store's Drafts. That is a write into a "
                + "store no allowlist named, so those rungs are unusable here whatever else they achieved; the "
                + "cross-store residue sweep removes what they left.";
            if (chosen == CorpusPlacementMethod.None)
            {
                return (false, outside + " No rung that stays in the target store verified. Refusing to build.");
            }

            return (true, outside + $" VERIFIED via {chosen}, which stays in the target store. Items will live in the "
                + "folders the plan names.");
        }

        if (probes != null && probes.Count > 0 && probes.Any(p => !p.TargetVisible))
        {
            string name = probes.First(p => !p.TargetVisible).TargetFolderName;
            return (false, $"Placement: REFUSED - the target folder '{name}' is not a folder of the store's VISIBLE tree, a named "
                + "folder under its root. Items placed there exist and no one can see them: on OAI-UNINDEXED, 2026-09-24, "
                + "GetDefaultFolder(olFolderInbox) on a PST attached with AddStoreEx returned the PST's nameless non-IPM root, "
                + "and 172 bystander items sat there while this probe said VERIFIED. Refusing to build.");
        }

        if (chosen == CorpusPlacementMethod.None && !targetIsDefaultStore)
        {
            return (false, "Placement: NOT ACHIEVABLE on this store. It is not the profile's default store, so it is probed "
                + "only with the rung measured to keep its first save in the store it is aimed at - "
                + string.Join(" and ", NonDefaultStoreLadder.Select(m => m.ToString()))
                + " - because every other rung files its item in the DEFAULT store's Drafts first, and it did not leave an "
                + "item in the target folder of the target store and in that folder's table. Build this store in a "
                + "profile where it IS the default (decided 2026-09-27, Q88 (a)). Refusing to build.");
        }

        if (chosen != CorpusPlacementMethod.None)
        {
            string extra = RequiresMove(chosen)
                ? " Items are moved after saving, so each one is written twice and the build is correspondingly "
                    + "slower; the manifest records the POST-move EntryID."
                : string.Empty;
            return (true, $"Placement: VERIFIED via {chosen}. Items will live in the folders the plan names." + extra);
        }

        // An unanswered check is not a failed rung. When nothing was proved absent the message says that
        // nothing was proved, so that nobody blames the store for what the measurement did.
        if (probes != null && probes.Count > 0
            && probes.Any(p => p.Error == null && p.ParentIsTargetFolder && !p.TableCheckConclusive)
            && !probes.Any(p => p.Error == null && p.ParentIsTargetFolder && p.TableCheckConclusive))
        {
            return (false, "Placement: UNPROVEN, not refused. At least one rung parented its item in the target "
                + "folder and the folder's TABLE could not be asked whether it carries it - the walk stopped short "
                + "rather than reaching the end. Nothing here says the store cannot place items; it says the check "
                + "did not answer, and building on an unanswered check is how a corpus that measures as empty gets "
                + "made. Re-run corpus-probe and read the inFolderTable column.");
        }

        return (false, "Placement: NOT ACHIEVABLE on this store. No method left an item in the folder it was meant "
            + $"for and visible in that folder's table; every item would be filed as a draft instead. A freshness "
            + $"sweep covers Inbox, Sent Items, Deleted Items and Junk Email and NOT Drafts, so it would select "
            + $"0 of {itemCount.ToString("N0", CultureInfo.InvariantCulture)} items. Refusing to build. The sweep "
            + "measurement is what this corpus exists for, and a corpus the sweep cannot see would look exactly like a "
            + "good one from the outside.");
    }
}
