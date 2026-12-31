// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text;

namespace OutlookAI.RemediationTools;

/// <summary>One body-size class of the corpus mixture and how often it is drawn.</summary>
/// <param name="Name">Stable identifier; appears in the manifest and the plan report.</param>
/// <param name="Weight">Relative frequency. Only the ratio between weights matters.</param>
/// <param name="MinBytes">Inclusive lower bound of the body length in this class.</param>
/// <param name="MaxBytes">Exclusive upper bound of the body length in this class.</param>
public sealed record CorpusSizeClass(string Name, int Weight, int MinBytes, int MaxBytes);

/// <summary>
/// One age band, expressed as "between MinDaysAgo and MaxDaysAgo before the anchor".
/// Bands exist so a measurement can state up front how many items a 7-day window and a
/// 60-day window are each expected to select - with one smooth age curve those two
/// numbers would be arithmetic on a distribution rather than a property of the plan
/// that anyone can read off before a single item is created.
/// </summary>
/// <param name="Name">Stable identifier; appears in the plan report.</param>
/// <param name="Weight">Relative frequency. Only the ratio between weights matters.</param>
/// <param name="MinDaysAgo">Inclusive lower bound of the age in days.</param>
/// <param name="MaxDaysAgo">Exclusive upper bound of the age in days.</param>
public sealed record CorpusDateBand(string Name, int Weight, int MinDaysAgo, int MaxDaysAgo);

/// <summary>How much of the corpus lands in one folder of the target store.</summary>
/// <param name="FolderId">Outlook default-folder id (6 Inbox, 5 Sent Items, 3 Deleted Items, 23 Junk Email).</param>
/// <param name="Name">Human-readable folder name for reports.</param>
/// <param name="Weight">Relative frequency. Only the ratio between weights matters.</param>
public sealed record CorpusFolderShare(int FolderId, string Name, int Weight);

/// <summary>
/// Everything that decides WHAT the corpus is. Two runs with an equal
/// <see cref="ShapeKey"/> describe byte-identical items, which is what lets a
/// measurement be repeated after a VM rollback.
/// <para>
/// <see cref="AnchorUtc"/> is deliberately a REQUIRED parameter rather than "now". A
/// corpus anchored on the wall clock would drift every time it was extended or rebuilt,
/// so the same seed would stop meaning the same corpus and every window measurement
/// taken against it would be comparing different populations.
/// </para>
/// </summary>
/// <param name="CorpusId">Short identifier embedded in every subject; distinguishes corpora within one store.</param>
/// <param name="Seed">The only source of randomness. Same seed, same corpus.</param>
/// <param name="AnchorUtc">The instant ages are measured back from. Never the current time.</param>
public sealed record CorpusPlanOptions(string CorpusId, long Seed, DateTime AnchorUtc)
{
    /// <summary>
    /// Default body-size mixture: mostly small mail, with a deliberate tail. The two
    /// largest classes are a reason the corpus exists - the sweep body cap and the
    /// response frame budget are both sized against quoted threads of tens of KB and the
    /// occasional monster of a few hundred KB, and a uniform corpus never produces one.
    /// <para>
    /// The top class deliberately runs PAST
    /// <see cref="OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap"/> (500 000
    /// chars), so roughly a fifth of it trips the per-item body cap. A corpus that
    /// stopped just below the cap could never show what capping costs or that the
    /// <c>itemsBodyCapped</c> counter is wired correctly.
    /// </para>
    /// </summary>
    public static IReadOnlyList<CorpusSizeClass> DefaultSizeClasses { get; } = new[]
    {
        new CorpusSizeClass("short", 45, 200, 1_200),
        new CorpusSizeClass("normal", 33, 1_200, 6_000),
        new CorpusSizeClass("long", 15, 6_000, 24_000),
        new CorpusSizeClass("quoted-thread", 6, 24_000, 96_000),
        new CorpusSizeClass("huge-thread", 1, 96_000, 640_000),
    };

    /// <summary>
    /// Default age mixture. The first three bands are cut exactly at the 1-day, 7-day and
    /// 60-day marks the freshness sweep is measured on, so the
    /// expected selection of each window is a band count rather than an estimate.
    /// </summary>
    public static IReadOnlyList<CorpusDateBand> DefaultDateBands { get; } = new[]
    {
        new CorpusDateBand("last-24h", 2, 0, 1),
        new CorpusDateBand("1d-7d", 6, 1, 7),
        new CorpusDateBand("7d-60d", 17, 7, 60),
        new CorpusDateBand("60d-1y", 30, 60, 365),
        new CorpusDateBand("1y-4y", 45, 365, 1_460),
    };

    /// <summary>Default folder mixture across the four folders the measurement sweeps.</summary>
    public static IReadOnlyList<CorpusFolderShare> DefaultFolders { get; } = new[]
    {
        new CorpusFolderShare(6, "Inbox", 55),
        new CorpusFolderShare(5, "Sent Items", 25),
        new CorpusFolderShare(3, "Deleted Items", 12),
        new CorpusFolderShare(23, "Junk Email", 8),
    };

    /// <summary>Body-size mixture. Defaults to <see cref="DefaultSizeClasses"/>.</summary>
    public IReadOnlyList<CorpusSizeClass> SizeClasses { get; init; } = DefaultSizeClasses;

    /// <summary>Age mixture. Defaults to <see cref="DefaultDateBands"/>.</summary>
    public IReadOnlyList<CorpusDateBand> DateBands { get; init; } = DefaultDateBands;

    /// <summary>Folder mixture. Defaults to <see cref="DefaultFolders"/>.</summary>
    public IReadOnlyList<CorpusFolderShare> Folders { get; init; } = DefaultFolders;

    /// <summary>
    /// The curated fixture population this plan describes, or null for the measurement corpus.
    /// <para>
    /// Null is the default and changes NOTHING about the corpus: the mixture above, every item's
    /// description and the shape key are exactly what they were, which is what keeps every corpus
    /// already built - and the <c>vm2</c> one every published measurement rests on - reproducible
    /// by the same four parameters. See <see cref="CorpusPopulation"/>.
    /// </para>
    /// </summary>
    public CorpusPopulationKind? Population { get; init; }

    /// <summary>
    /// Who a population's mailbox belongs to - derived from the store it is built into, see
    /// <see cref="CorpusMailboxOwner.ForStore"/>. Required with <see cref="Population"/>, ignored
    /// without it.
    /// </summary>
    public CorpusMailboxOwner? Owner { get; init; }

    /// <summary>
    /// Whether a population carries its UNDATED items - the hub's twelve and the bystander's
    /// forty-two appointments, contacts and tasks (population version 2). <b>THE switch for them, and
    /// it is OFF</b>: decided by the maintainer 2026-10-03 (Q98 (a)), after the first guest run showed
    /// that every one of those kinds is DATED once it is saved into a PST - the store holds a
    /// <c>PR_MESSAGE_DELIVERY_TIME</c>, and Outlook refuses to remove it (Docs/live-tier-on-the-vm.md
    /// section 3b). So a population is built from its dated items alone: the hub 56, the bystander
    /// 300, the identity store 8, as it always was. They come back only if a measurement on the
    /// indexed guest shows the index leaves those kinds undated after all (Q98 (f)); to bring them
    /// back, change this default - the undated probe, the census's undated checks and their T1 tests
    /// are kept for that, and run on any plan that sets it. (Measured 2026-10-03: the index dates an
    /// appointment and a task, and leaves only a CONTACT undated - so what came back is
    /// <see cref="IncludeUndatedContacts"/>, on the indexed guest, and this switch stays off.)
    /// <para>
    /// NOT part of <see cref="ShapeKey"/>, on purpose. The undated items are a population's LAST
    /// ordinals and every item's description is the same either way, so a population without them is
    /// a prefix of one with them - the same relation the key already allows between a corpus and its
    /// extension. A hub built without them can be torn down, re-anchored or extended by a tool that
    /// has the switch on, and T1 holds the prefix.
    /// </para>
    /// </summary>
    public bool IncludeUndatedItems { get; init; }

    /// <summary>
    /// Whether a hub or bystander population carries UNDATED CONTACTS - and of the undated kinds,
    /// contacts alone: the hub twelve, the bystander forty-two, the counts version 2 sized its undated
    /// rows for. <b>For the INDEXED guest only</b> - decided on the maintainer's behalf 2026-10-03
    /// (Q98 (f), D62 of Docs/overnight-review-2026-10-03.md), after the indexed guest measured what the
    /// Windows Search index makes of each kind saved into a PST: an appointment and a task get
    /// <c>System.Message.DateReceived</c> = their creation time, a contact gets NONE. So a contact is
    /// the one undated row <c>LiveOrderKeyCollationTests</c> can have, and those tests run only where
    /// there is an index (<c>Requires=SearchIndex</c>). Appointments and tasks stay out: dated at build
    /// time, they would become the hub's newest indexed rows and break the frontier design.
    /// <para>
    /// A contact is undated IN THE INDEX, not in the store: the PST gives it a delivery time on its
    /// first save and Outlook refuses to remove it (measured 2026-09-27). So these contacts are built
    /// without the removal attempt, the probe and the read-back do not ask the store for "no delivery
    /// time", and <c>corpus-indexed</c> is where their being undated is checked
    /// (<see cref="CorpusPopulation.UndatedCriterion"/>).
    /// </para>
    /// <para>
    /// PART of <see cref="ShapeKey"/> (<see cref="UndatedContactsShapeKeyMarker"/>), unlike
    /// <see cref="IncludeUndatedItems"/>: the contacts take the ordinals after the dated items, where
    /// the full undated set puts appointments, so the two are different populations and no tool may
    /// continue one as the other. Exclusive with <see cref="IncludeUndatedItems"/>; refused for the
    /// identity population, which carries no undated item.
    /// </para>
    /// </summary>
    public bool IncludeUndatedContacts { get; init; }

    /// <summary>
    /// What a population's shape key carries after its kind, version and owner when it holds undated
    /// contacts (<see cref="IncludeUndatedContacts"/>). <c>Testbed/guest/Reset-HubPopulation.ps1</c> and
    /// the frontier test read it off a manifest's header, so a rebuild reproduces the population it
    /// tears down.
    /// </summary>
    public const string UndatedContactsShapeKeyMarker = "|u:contacts";

    /// <summary>Whether <paramref name="shapeKey"/> - a manifest header's - is a population's that holds undated contacts.</summary>
    public static bool ShapeKeyCarriesUndatedContacts(string? shapeKey)
        => shapeKey != null && shapeKey.EndsWith(UndatedContactsShapeKeyMarker, StringComparison.Ordinal);

    /// <summary>
    /// Whether a hub or bystander population carries ALL THREE non-mail kinds the way the INDEXED guest
    /// can hold them deterministically - decided by the maintainer 2026-10-03 (his answer (b) to D62,
    /// "all three kinds"; how, decided on his behalf: D126-D130 of Docs/overnight-review-2026-10-03.md).
    /// Version 2's full set, at its ordinals and counts - the hub four appointments, four contacts and
    /// four tasks, the bystander fourteen of each - with each kind given the date the index can be
    /// held to:
    /// <list type="bullet">
    /// <item><description>a CONTACT keeps the delivery time a PST gives it and Outlook will not remove;
    /// the index gives a contact NO <c>System.Message.DateReceived</c> (measured 2026-10-03, Q98 (f)), so
    /// the contacts are the undated rows <c>LiveOrderKeyCollationTests</c> measure;</description></item>
    /// <item><description>an APPOINTMENT and a TASK, which the index DATES, are dated by the PLAN: their
    /// delivery time is written after the first save, like mail's, to an instant OLDER than every dated
    /// item of the population (<see cref="CorpusPopulation.PlannedDeliveryUtc"/>) - so neither ever
    /// becomes the newest row a frontier, a "most recent" read or a date window sees, and where each
    /// sorts is fixed by the seed and the anchor rather than by when the build ran. The build reads every
    /// one back from the store, and <c>corpus-indexed</c> holds the index to the same instant.</description></item>
    /// </list>
    /// PART of <see cref="ShapeKey"/> (<see cref="AllKindsShapeKeyMarker"/>): the appointments and tasks
    /// carry a date the other two undated options do not give them. Exclusive with
    /// <see cref="IncludeUndatedItems"/> and <see cref="IncludeUndatedContacts"/>; refused for the identity
    /// population, which carries no undated item.
    /// </summary>
    public bool IncludeAllKinds { get; init; }

    /// <summary>
    /// What a population's shape key carries after its kind, version and owner when it holds all three
    /// non-mail kinds (<see cref="IncludeAllKinds"/>).
    /// </summary>
    public const string AllKindsShapeKeyMarker = "|u:all-kinds";

    /// <summary>Whether <paramref name="shapeKey"/> - a manifest header's - is a population's that holds all three non-mail kinds.</summary>
    public static bool ShapeKeyCarriesAllKinds(string? shapeKey)
        => shapeKey != null && shapeKey.EndsWith(AllKindsShapeKeyMarker, StringComparison.Ordinal);

    /// <summary>
    /// A stable digest of everything except the item COUNT, so a resumed or extended run
    /// can prove it is adding to the same corpus. The count is excluded on purpose: item
    /// N's description never depends on how many items were asked for, which is what
    /// makes "build 20 000 more" an addition rather than a silent rewrite of the first
    /// 20 000 (see <see cref="CorpusPlan.Describe"/>).
    /// <para>
    /// A population appends its kind, its format version and its owner, so a population's
    /// manifest can never be continued as a corpus's or as another store's population. Without
    /// one the key is byte-identical to what it has always been. A population carrying undated
    /// contacts appends <see cref="UndatedContactsShapeKeyMarker"/> after that, and one carrying all three
    /// non-mail kinds <see cref="AllKindsShapeKeyMarker"/>.
    /// </para>
    /// </summary>
    public string ShapeKey => BaseShapeKey
        + (Population == null || Owner == null
            ? string.Empty
            : CorpusPopulation.ShapeKeySuffixFor(Population.Value, Owner)
                + (IncludeUndatedContacts ? UndatedContactsShapeKeyMarker : string.Empty)
                + (IncludeAllKinds ? AllKindsShapeKeyMarker : string.Empty));

    private string BaseShapeKey
    {
        get
        {
            var sb = new StringBuilder();
            sb.Append("v1|").Append(CorpusId).Append('|').Append(Seed.ToString(CultureInfo.InvariantCulture))
                .Append('|')
                .Append(DateTime.SpecifyKind(AnchorUtc, DateTimeKind.Utc).ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
            foreach (CorpusSizeClass c in SizeClasses)
            {
                sb.Append("|s:").Append(c.Name).Append(':').Append(c.Weight)
                    .Append(':').Append(c.MinBytes).Append(':').Append(c.MaxBytes);
            }

            foreach (CorpusDateBand b in DateBands)
            {
                sb.Append("|d:").Append(b.Name).Append(':').Append(b.Weight)
                    .Append(':').Append(b.MinDaysAgo).Append(':').Append(b.MaxDaysAgo);
            }

            foreach (CorpusFolderShare f in Folders)
            {
                sb.Append("|f:").Append(f.FolderId).Append(':').Append(f.Weight);
            }

            return sb.ToString();
        }
    }
}

/// <summary>
/// What KIND of Outlook item a planned item is. Everything the measurement corpus builds is
/// <see cref="Mail"/>; the other kinds exist only in a fixture population, and every one of them
/// is UNDATED - it carries no <c>PR_MESSAGE_DELIVERY_TIME</c>, so the index gives it no
/// <c>System.Message.DateReceived</c>.
/// <para>
/// <b>Why undated items are built at all (decided 2026-09-24, Q70 follow-up (a)).</b> The index
/// tier sorts by <c>System.Message.DateReceived DESC</c>, and since gap B3 a store-scoped search
/// admits every item class - so where the Windows Search provider sorts a row with NO received
/// date decides whether such rows can crowd real mail out of a <c>TOP n</c>.
/// <c>LiveOrderKeyCollationTests</c> exist to measure exactly that, and on a store holding
/// nothing but dated mail they measured nothing. These kinds are what they measure.
/// </para>
/// </summary>
public enum CorpusItemKind
{
    /// <summary>Dated mail, placed in its folder with the verified placement rung and dated with the verified date rung.</summary>
    Mail = 0,

    // 1 was an UNSENT DRAFT, and it is gone on purpose. Outlook files a new unsent item in the
    // profile's DEFAULT store's Drafts on its first save, whichever store's folder created it -
    // measured on OAI-UNINDEXED 2026-09-24, where every probe rung that failed between that save and
    // its move left its item in Corpus B's Drafts, a store no allowlist named. A population is never
    // built into the default store, so a draft could only be made in one by writing into another
    // store first; the undated rows the order-key tests need come from the three kinds below, none of
    // which is ever unsent - and the undated probe proves, per kind, that its save stays in the target
    // store before any is built. Do not bring it back without a way to make a draft in place.

    /// <summary>A plain appointment in the Calendar - no attendees, so never a meeting and never sent; no reminder.</summary>
    Appointment = 2,

    /// <summary>A contact in Contacts, with no e-mail address.</summary>
    Contact = 3,

    /// <summary>A task in Tasks, with no due date and no reminder.</summary>
    Task = 4,
}

/// <summary>
/// WHERE a population's undated items must be undated - which decides what its write path does,
/// what its probe and read-back require, and what <c>corpus-indexed</c> reports. See
/// <see cref="CorpusPopulation.UndatedCriterion"/>.
/// </summary>
public enum CorpusUndatedCriterion
{
    /// <summary>The population carries no undated item.</summary>
    None = 0,

    /// <summary>
    /// In the STORE: no <c>PR_MESSAGE_DELIVERY_TIME</c>, removed after the first save and checked by the
    /// probe and the read-back - version 2's design, <see cref="CorpusPlanOptions.IncludeUndatedItems"/>.
    /// A PST refuses it for every kind (measured 2026-09-27), which is why that switch is off.
    /// </summary>
    StoreHoldsNoDate = 1,

    /// <summary>
    /// In the INDEX: no <c>System.Message.DateReceived</c> - true of a contact saved into a PST although
    /// the store gives it a delivery time Outlook will not remove (measured on the indexed guest
    /// 2026-10-03, Q98 (f)). Nothing tries to remove that delivery time, the probe and the read-back
    /// do not ask for its absence, and <c>corpus-indexed</c> checks the index's own column -
    /// <see cref="CorpusPlanOptions.IncludeUndatedContacts"/>.
    /// </summary>
    IndexHoldsNoDate = 2,

    /// <summary>
    /// Held to the INDEX, kind by kind - <see cref="CorpusPlanOptions.IncludeAllKinds"/>, the indexed guest's
    /// all-kinds populations (D62 (b), 2026-10-03). A CONTACT as under <see cref="IndexHoldsNoDate"/>: the
    /// store keeps its delivery time, nothing removes it, and the index must give it no received date. An
    /// APPOINTMENT and a TASK get a PLANNED delivery time written after their first save
    /// (<see cref="CorpusUndatedDetail.DeliveryUtc"/>), read back from the store by the build, and the index
    /// must date them at exactly that instant.
    /// </summary>
    IndexDatesAsPlanned = 3,
}

/// <summary>What each <see cref="CorpusUndatedCriterion"/> asks of the STORE. Pure.</summary>
public static class CorpusUndatedCriteria
{
    /// <summary>
    /// Whether the store must hold NO delivery time on an undated item - only
    /// <see cref="CorpusUndatedCriterion.StoreHoldsNoDate"/>, version 2's design, whose write path removes it.
    /// Every criterion held to the index leaves the PST's own delivery time where it is.
    /// </summary>
    public static bool StoreMustHoldNoDate(CorpusUndatedCriterion criterion)
        => criterion == CorpusUndatedCriterion.StoreHoldsNoDate;
}

/// <summary>The fixed Outlook facts about each <see cref="CorpusItemKind"/>. Pure.</summary>
public static class CorpusItemKinds
{
    /// <summary>Outlook default-folder id for the Calendar.</summary>
    public const int CalendarFolderId = 9;

    /// <summary>Outlook default-folder id for Contacts.</summary>
    public const int ContactsFolderId = 10;

    /// <summary>Outlook default-folder id for Tasks.</summary>
    public const int TasksFolderId = 13;

    /// <summary>Outlook default-folder id for Drafts - not an undated kind's home; see <see cref="CorpusItemKind"/>.</summary>
    public const int DraftsFolderId = 16;

    /// <summary>The undated kinds, in the order a build and a probe take them.</summary>
    public static IReadOnlyList<CorpusItemKind> Undated { get; } = new[]
    {
        CorpusItemKind.Appointment, CorpusItemKind.Contact, CorpusItemKind.Task,
    };

    /// <summary>Whether items of this kind are undated.</summary>
    public static bool IsUndated(CorpusItemKind kind) => kind != CorpusItemKind.Mail;

    /// <summary>The default folder an undated kind lives in. Mail has no single folder and is refused.</summary>
    public static int FolderIdOf(CorpusItemKind kind) => kind switch
    {
        CorpusItemKind.Appointment => CalendarFolderId,
        CorpusItemKind.Contact => ContactsFolderId,
        CorpusItemKind.Task => TasksFolderId,
        _ => throw new ArgumentOutOfRangeException(nameof(kind), "Mail is placed by the plan, not by its kind."),
    };

    /// <summary>The OlItemType <c>Items.Add</c> is given for this kind.</summary>
    public static int OlItemTypeOf(CorpusItemKind kind) => kind switch
    {
        CorpusItemKind.Mail => 0,
        CorpusItemKind.Appointment => 1,
        CorpusItemKind.Contact => 2,
        CorpusItemKind.Task => 3,
        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
    };

    /// <summary>The message class an item of this kind must read back with.</summary>
    public static string MessageClassOf(CorpusItemKind kind) => kind switch
    {
        CorpusItemKind.Mail => "IPM.Note",
        CorpusItemKind.Appointment => "IPM.Appointment",
        CorpusItemKind.Contact => "IPM.Contact",
        CorpusItemKind.Task => "IPM.Task",
        _ => throw new ArgumentOutOfRangeException(nameof(kind)),
    };

    /// <summary>The kind whose home is default folder <paramref name="folderId"/>, or null.</summary>
    public static CorpusItemKind? UndatedKindOfFolder(int folderId) => folderId switch
    {
        CalendarFolderId => CorpusItemKind.Appointment,
        ContactsFolderId => CorpusItemKind.Contact,
        TasksFolderId => CorpusItemKind.Task,
        _ => null,
    };
}

/// <summary>One item the corpus is supposed to contain. Pure data - no COM, no I/O.</summary>
/// <param name="Ordinal">1-based position in the corpus; encoded in the subject.</param>
/// <param name="FolderId">Outlook default-folder id the item belongs in.</param>
/// <param name="Subject">Carries both subject tags and the ordinal.</param>
/// <param name="BodyBytes">Exact length of the body <see cref="CorpusPlan.BuildBody"/> produces.</param>
/// <param name="ReceivedUtc">
/// Intended PR_MESSAGE_DELIVERY_TIME. For an UNDATED item (<see cref="IsUndated"/>) there is no such
/// instant and this is <see cref="UndatedInstant"/>: <see cref="DateTime.MinValue"/>, chosen so that a
/// consumer that forgets to skip undated items fails loudly or counts them OUT of every window, never
/// silently in.
/// </param>
/// <param name="SentUtc">Intended PR_CLIENT_SUBMIT_TIME; never later than the received instant. <see cref="UndatedInstant"/> for an undated item.</param>
/// <param name="IsRead">Intended read state.</param>
/// <param name="SizeClass">Which size class produced the body length.</param>
/// <param name="DateBand">Which age band produced the received instant; "undated" for an undated item.</param>
/// <param name="Kind">What kind of Outlook item it is. <see cref="CorpusItemKind.Mail"/> for every measurement-corpus item.</param>
public sealed record CorpusItemSpec(
    int Ordinal,
    int FolderId,
    string Subject,
    int BodyBytes,
    DateTime ReceivedUtc,
    DateTime SentUtc,
    bool IsRead,
    string SizeClass,
    string DateBand,
    CorpusItemKind Kind = CorpusItemKind.Mail)
{
    /// <summary>The placeholder an undated item carries in both date fields.</summary>
    public static DateTime UndatedInstant { get; } = DateTime.SpecifyKind(DateTime.MinValue, DateTimeKind.Utc);

    /// <summary>Whether the item has no received date at all - every kind but mail.</summary>
    public bool IsUndated => CorpusItemKinds.IsUndated(Kind);
}

/// <summary>
/// Which corpus generation a subject belongs to. Three values, not two: "an item of an older
/// corpus" is a different fact from "not a corpus item", and collapsing them is what would let
/// an old-tagged corpus be quietly unmatched instead of reported.
/// </summary>
public enum CorpusSubjectKind
{
    /// <summary>Not an item of the corpus being asked about.</summary>
    NotCorpus = 0,

    /// <summary>An item carrying <see cref="CorpusPlan.SubjectTag"/> - one this build owns.</summary>
    Current = 1,

    /// <summary>
    /// An item carrying <see cref="CorpusPlan.LegacySubjectTag"/>: built before 2026-08-25,
    /// when the corpus shared the live tier's artifact tag. Recognised so it can be REPORTED;
    /// never deletable or rewritable by this build.
    /// </summary>
    Legacy = 2,
}

/// <summary>
/// The pure half of the corpus generator: given a seed and a shape it says exactly what
/// item number N is, with no clock, no COM and no I/O. Everything the T1 tier can pin
/// about the corpus lives here; <see cref="ComCorpusMailbox"/> only carries these
/// descriptions into a PST.
/// <para>
/// <b>Determinism.</b> Every field is derived by hashing (seed, ordinal, field) - there
/// is no mutable generator state and no <c>Random</c>, whose sequence for a given seed
/// is explicitly not a contract across framework versions. Two consequences the design
/// leans on: items may be produced in any order, or across any number of interrupted
/// runs, and still come out identical; and item N never changes when the requested item
/// COUNT changes, so extending a corpus adds to it instead of invalidating it.
/// </para>
/// </summary>
public sealed class CorpusPlan
{
    /// <summary>
    /// The tag every corpus item carries, and it is deliberately NOT the live tier's artifact tag
    /// (<c>LiveOutlookTestMailer.SubjectTag</c> in the test project).
    /// <para>
    /// <b>Why they differ.</b> They used to be the same string, which put the whole
    /// measurement corpus one sweep away from deletion. The live tier's post-run artifact
    /// sweep walks every store in <c>expectedStoreDisplayNames</c>, counts subjects carrying
    /// the artifact tag and deletes what it finds; its folder set covers four of the corpus's
    /// five populated folders, so on the documented layout that is ~21 000 items removed
    /// through the tested helpers, inside the safety rules, with nothing to stop it.
    /// Declaring the corpus store a bystander turned that into a write-guard refusal - safe,
    /// but wrong, because a run whose normal outcome is a refusal gets muted. A separate tag
    /// makes a corpus item unable to match an artifact sweep BY CONSTRUCTION rather than by
    /// configuration.
    /// </para>
    /// <para>
    /// The property that has to hold is on the bracket-free FRAGMENT, not on the bracketed
    /// tag: the sweep counts with a DASL <c>LIKE '%OutlookAI-McpTest%'</c> prefilter and then
    /// a <c>Contains</c> on that same bracket-free text. So no corpus subject may contain
    /// the live sweep's fragment (<c>LiveArtifactSweep.TagText</c>) anywhere, and no artifact subject may
    /// contain <see cref="DaslCountFragment"/>. T1's <c>CorpusTagSeparationTests</c> holds
    /// both directions; a comment could not.
    /// </para>
    /// <para>
    /// A corpus item is still deleted by the two independent keys AGENTS.md mailbox-safety
    /// rule 2 requires - an EntryID this run's manifest recorded AND an ordinal tag match on
    /// the re-read subject. Only WHICH tag is matched changed.
    /// </para>
    /// </summary>
    public const string SubjectTag = "[OutlookAI-Corpus]";

    /// <summary>
    /// The tag corpora built before 2026-08-25 carry in place of <see cref="SubjectTag"/>. A
    /// frozen historical literal rather than a reference to the live tier's artifact tag: it
    /// records what is sitting in an old PST and
    /// must not move if the artifact tag ever does.
    /// <para>
    /// It exists so an old corpus is RECOGNISED rather than silently unmatched. Without it
    /// every tag-matching path just fails to find those items - a census reports every ordinal
    /// missing, a teardown refuses each id one at a time - and neither says the real reason.
    /// <see cref="ClassifySubject"/> names the case; <see cref="TryParseOrdinal"/>, and
    /// therefore every delete and rewrite predicate, still says NO to it.
    /// </para>
    /// </summary>
    public const string LegacySubjectTag = "[OutlookAI-McpTest]";

    /// <summary>Opening delimiter of the corpus tag: <c>[OutlookAI-Corpus:&lt;id&gt;#&lt;ordinal&gt;]</c>.</summary>
    public const string CorpusTagOpen = "[OutlookAI-Corpus:";

    /// <summary>
    /// Bracket-free fragment for a DASL LIKE prefilter, matching the pattern the live
    /// suite uses. A superset of real matches by construction, so a LIKE count of zero
    /// proves a corpus count of zero; the authoritative per-item test is always the
    /// ordinal <see cref="TryParseOrdinal"/> on the re-read subject.
    /// </summary>
    public const string DaslCountFragment = "OutlookAI-Corpus";

    /// <summary>
    /// A bracket-free DASL LIKE fragment selecting ONE ordinal of one corpus:
    /// <c>OutlookAI-Corpus:&lt;id&gt;#&lt;ordinal&gt;</c>. Bracket-free is not tidiness - a
    /// <c>[</c> inside a LIKE pattern opens a character class, which is the exact mechanism
    /// that once destroyed real mail, so the tag's own brackets are cut off rather than
    /// escaped.
    /// <para>
    /// It exists because a fragment matching the WHOLE corpus is useless for finding one
    /// item: a probe looking for its own item in a folder that already holds 22 000 corpus
    /// items had to walk the lot, gave up at its row cap, and reported the item ABSENT from
    /// the folder table. The refusal that followed was correct about what it saw and wrong
    /// about the store.
    /// </para>
    /// <para>
    /// An id containing <c>_</c> makes this a SUPERSET rather than an exact match, because
    /// <c>_</c> is DASL's single-character wildcard. That is safe by construction: every
    /// caller re-checks the row's EntryID, and this fragment is only ever used to read.
    /// </para>
    /// </summary>
    public static string DaslSubjectFragment(string corpusId, int ordinal)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        // D7, because that is exactly how BuildSubject renders an ordinal. A fragment that
        // rendered it unpadded would match nothing for every ordinal below 1 000 000.
        return DaslCountFragment + ":" + corpusId + "#" + ordinal.ToString("D7", CultureInfo.InvariantCulture);
    }

    private static readonly string[] Vocabulary =
    {
        "invoice", "renewal", "handover", "provisioning", "porting", "sip", "trunk", "outage",
        "maintenance", "window", "escalation", "contract", "quote", "migration", "rollout",
        "onboarding", "offboarding", "credentials", "firewall", "latency", "jitter", "codec",
        "voicemail", "routing", "dial", "plan", "tariff", "peering", "capacity", "handset",
        "provision", "ticket", "incident", "review", "approval", "budget", "forecast",
        "schedule", "deployment", "certificate", "expiry", "backup", "restore", "failover",
    };

    private static readonly string[] SubjectPrefixes = { "", "", "", "RE: ", "RE: ", "FW: " };

    private readonly CorpusPlanOptions _options;
    private readonly CorpusPopulation? _population;
    private readonly int _sizeWeightTotal;
    private readonly int _dateWeightTotal;
    private readonly int _folderWeightTotal;

    /// <summary>Builds a plan and validates the shape. Throws on a shape no corpus could satisfy.</summary>
    public CorpusPlan(CorpusPlanOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (string.IsNullOrWhiteSpace(options.CorpusId))
        {
            throw new ArgumentException("A corpus needs an id - it goes in every subject.", nameof(options));
        }

        foreach (char c in options.CorpusId)
        {
            // The id lands inside the subject tag that teardown matches ordinally, so it
            // must not contain a delimiter of that tag or a DASL wildcard character.
            if (!char.IsAsciiLetterOrDigit(c) && c != '-' && c != '_')
            {
                throw new ArgumentException("Corpus id must be ASCII letters, digits, '-' or '_'.", nameof(options));
            }
        }

        if (options.AnchorUtc.Kind == DateTimeKind.Local)
        {
            throw new ArgumentException("Anchor must be UTC, never local - a local anchor moves with the VM's time zone.", nameof(options));
        }

        _sizeWeightTotal = SumWeights(options.SizeClasses.Select(c => c.Weight), "size classes");
        _dateWeightTotal = SumWeights(options.DateBands.Select(b => b.Weight), "date bands");
        _folderWeightTotal = SumWeights(options.Folders.Select(f => f.Weight), "folders");

        foreach (CorpusSizeClass c in options.SizeClasses)
        {
            if (c.MinBytes < 1 || c.MaxBytes <= c.MinBytes)
            {
                throw new ArgumentException($"Size class '{c.Name}' has an empty byte range.", nameof(options));
            }
        }

        foreach (CorpusDateBand b in options.DateBands)
        {
            if (b.MinDaysAgo < 0 || b.MaxDaysAgo <= b.MinDaysAgo)
            {
                throw new ArgumentException($"Date band '{b.Name}' has an empty day range.", nameof(options));
            }
        }

        _options = options;
        _population = options.Population == null ? null : CorpusPopulation.Create(options);
    }

    /// <summary>The shape this plan was built from.</summary>
    public CorpusPlanOptions Options => _options;

    /// <summary>The curated population this plan describes, or null for the measurement corpus.</summary>
    public CorpusPopulation? Population => _population;

    /// <summary>
    /// The item count a population FIXES, or null for the measurement corpus, whose count is the
    /// caller's to choose. A population's count is part of its structure - which ordinal is
    /// threaded, which carries which attachment - so asking for a different one is an error, not
    /// an extension.
    /// </summary>
    public int? FixedItemCount => _population?.ItemCount;

    /// <summary>
    /// Everything item <paramref name="ordinal"/> carries beyond subject, body, dates and read
    /// state - sender, recipients, attachments, conversation - or null for a measurement-corpus
    /// item, which carries none of them.
    /// </summary>
    public CorpusItemEnrichment? Enrich(int ordinal) => _population?.Enrich(ordinal);

    /// <summary>
    /// What an UNDATED population item carries beyond subject and body - an appointment's hour, a
    /// contact's name - or null for every dated item and for every measurement-corpus item.
    /// </summary>
    public CorpusUndatedDetail? UndatedDetail(int ordinal) => _population?.UndatedDetail(ordinal);

    /// <summary>
    /// A readable name for a folder id: a population's own subfolder as its store-relative path,
    /// an Outlook default folder by its English name, anything else by number.
    /// </summary>
    public string FolderLabel(int folderId)
        => _population?.FolderLabel(folderId) ?? folderId switch
        {
            3 => "Deleted Items",
            4 => "Outbox",
            5 => "Sent Items",
            6 => "Inbox",
            CorpusItemKinds.CalendarFolderId => "Calendar",
            CorpusItemKinds.ContactsFolderId => "Contacts",
            CorpusItemKinds.TasksFolderId => "Tasks",
            16 => "Drafts",
            23 => "Junk Email",
            0 => "created folder",
            _ => "folder " + folderId.ToString(CultureInfo.InvariantCulture),
        };

    /// <summary>
    /// What item <paramref name="ordinal"/> is. Depends only on the seed, the ordinal and
    /// the shape - never on the total count, the clock, or what has already been built.
    /// </summary>
    public CorpusItemSpec Describe(int ordinal)
    {
        if (ordinal < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(ordinal), "Ordinals are 1-based.");
        }

        if (_population != null)
        {
            return _population.Describe(ordinal);
        }

        CorpusFolderShare folder = PickWeighted(_options.Folders, f => f.Weight, _folderWeightTotal, Draw(ordinal, StreamFolder));
        CorpusSizeClass sizeClass = PickWeighted(_options.SizeClasses, c => c.Weight, _sizeWeightTotal, Draw(ordinal, StreamSizeClass));
        CorpusDateBand band = PickWeighted(_options.DateBands, b => b.Weight, _dateWeightTotal, Draw(ordinal, StreamDateBand));

        int bodyBytes = sizeClass.MinBytes
            + (int)(Draw(ordinal, StreamBodyBytes) % (ulong)(sizeClass.MaxBytes - sizeClass.MinBytes));

        // Age in whole seconds inside the band, so two items in the same band are almost
        // never simultaneous and an ORDER BY on the received date is well defined.
        long bandSeconds = (long)(band.MaxDaysAgo - band.MinDaysAgo) * 86_400L;
        long ageSeconds = ((long)band.MinDaysAgo * 86_400L)
            + (long)(Draw(ordinal, StreamAgeSeconds) % (ulong)bandSeconds);
        DateTime receivedUtc = DateTime.SpecifyKind(_options.AnchorUtc, DateTimeKind.Utc).AddSeconds(-ageSeconds);

        // A sent item is its own origin, so submit time equals delivery time there. For
        // everything else the submit time precedes delivery by a transport delay, which is
        // what a real message looks like to a filter that reads either date property - and
        // the freshness sweep's DASL filter reads both.
        bool isSentFolder = folder.FolderId == SentItemsFolderId;
        int transportSeconds = isSentFolder ? 0 : (int)(Draw(ordinal, StreamTransport) % 600UL);
        DateTime sentUtc = receivedUtc.AddSeconds(-transportSeconds);

        // Sent and deleted mail reads as read; a minority of inbox/junk mail stays unread,
        // so an unread-only filter selects a genuinely different population.
        bool isRead = isSentFolder
            || folder.FolderId == DeletedItemsFolderId
            || Draw(ordinal, StreamRead) % 100UL >= 22UL;

        return new CorpusItemSpec(
            ordinal,
            folder.FolderId,
            BuildSubject(ordinal),
            bodyBytes,
            receivedUtc,
            sentUtc,
            isRead,
            sizeClass.Name,
            band.Name);
    }

    /// <summary>
    /// The subject of item <paramref name="ordinal"/>: the corpus tag, then the per-item tag
    /// carrying the id and the zero-padded ordinal, then readable words. Both tags come first
    /// so an ordinal Contains still finds them if a mail client later prepends its own "RE:".
    /// <para>
    /// Neither tag contains the live sweep's fragment (<c>LiveArtifactSweep.TagText</c>), which is what
    /// keeps a corpus item invisible to the live tier's artifact sweep.
    /// </para>
    /// </summary>
    public string BuildSubject(int ordinal)
    {
        if (_population != null)
        {
            return _population.BuildSubject(ordinal);
        }

        ulong r = Draw(ordinal, StreamSubject);
        var sb = new StringBuilder(96);
        sb.Append(SubjectTag).Append(CorpusTagOpen).Append(_options.CorpusId).Append('#')
            .Append(ordinal.ToString("D7", CultureInfo.InvariantCulture)).Append("] ")
            .Append(SubjectPrefixes[(int)(r % (ulong)SubjectPrefixes.Length)]);
        int words = 3 + (int)((r >> 8) % 5UL);
        for (int i = 0; i < words; i++)
        {
            if (i > 0)
            {
                sb.Append(' ');
            }

            sb.Append(Vocabulary[(int)(Draw(ordinal, StreamSubject + 1 + i) % (ulong)Vocabulary.Length)]);
        }

        return sb.ToString();
    }

    /// <summary>
    /// Reads the ordinal back out of a subject, ORDINALLY and with no pattern matching of
    /// any kind - this is the parse a teardown leans on, and the incident this codebase
    /// carries scars from was caused by treating a subject as a wildcard pattern where
    /// the tag's own brackets became a character class. Returns false unless the subject
    /// carries the CURRENT corpus tag AND a per-item tag whose id matches exactly.
    /// <para>
    /// A subject carrying <see cref="LegacySubjectTag"/> instead returns FALSE here, which is
    /// what keeps every delete and rewrite predicate closed against a corpus this build cannot
    /// prove it understands. Use <see cref="ClassifySubject"/> when the caller needs to tell
    /// "not a corpus item" from "an item of an older corpus".
    /// </para>
    /// </summary>
    public static bool TryParseOrdinal(string? subject, string? corpusId, out int ordinal)
        => ClassifySubject(subject, corpusId, out ordinal) == CorpusSubjectKind.Current;

    /// <summary>
    /// Says which corpus generation a subject belongs to, and reads its ordinal out either
    /// way. Ordinal string operations only - no pattern matching of any kind.
    /// <para>
    /// The per-item tag is unchanged across the generations, so the fixed tag in front of it
    /// is what tells them apart: <see cref="SubjectTag"/> for a corpus this build owns,
    /// <see cref="LegacySubjectTag"/> for one built before 2026-08-25. A subject somehow
    /// carrying both is CURRENT - the current tag is the one this build wrote, and a later
    /// arrival cannot take that away.
    /// </para>
    /// </summary>
    /// <param name="subject">The subject as just re-read from the item.</param>
    /// <param name="corpusId">The corpus whose items are being looked for.</param>
    /// <param name="ordinal">The parsed ordinal for both <see cref="CorpusSubjectKind.Current"/> and <see cref="CorpusSubjectKind.Legacy"/>; 0 otherwise.</param>
    public static CorpusSubjectKind ClassifySubject(string? subject, string? corpusId, out int ordinal)
    {
        ordinal = 0;
        if (subject == null || string.IsNullOrEmpty(corpusId))
        {
            return CorpusSubjectKind.NotCorpus;
        }

        bool current = subject.Contains(SubjectTag, StringComparison.Ordinal);
        bool legacy = !current && subject.Contains(LegacySubjectTag, StringComparison.Ordinal);
        if (!current && !legacy)
        {
            return CorpusSubjectKind.NotCorpus;
        }

        string open = CorpusTagOpen + corpusId + "#";
        int start = subject.IndexOf(open, StringComparison.Ordinal);
        if (start < 0)
        {
            return CorpusSubjectKind.NotCorpus;
        }

        int digitsStart = start + open.Length;
        int close = subject.IndexOf(']', digitsStart);
        if (close <= digitsStart)
        {
            return CorpusSubjectKind.NotCorpus;
        }

        string digits = subject.Substring(digitsStart, close - digitsStart);
        if (!int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out ordinal) || ordinal < 1)
        {
            ordinal = 0;
            return CorpusSubjectKind.NotCorpus;
        }

        return current ? CorpusSubjectKind.Current : CorpusSubjectKind.Legacy;
    }

    /// <summary>
    /// The body of an item, exactly <see cref="CorpusItemSpec.BodyBytes"/> ASCII
    /// characters long. Larger bodies are built as a quoted reply chain rather than one
    /// wall of text, because that is the shape a real long thread has and it is quoted
    /// history - not prose - that the sweep body cap is sized against.
    /// </summary>
    public string BuildBody(CorpusItemSpec spec)
    {
        ArgumentNullException.ThrowIfNull(spec);
        if (_population != null)
        {
            // A population body is written text rather than a byte-count target, and its
            // description already carries the exact length of it.
            return _population.BuildBody(spec.Ordinal);
        }

        var sb = new StringBuilder(spec.BodyBytes + 128);
        int paragraph = 0;
        while (sb.Length < spec.BodyBytes)
        {
            int quoteDepth = paragraph == 0 ? 0 : Math.Min(paragraph, 6);
            string quote = new('>', quoteDepth);
            if (quoteDepth > 0)
            {
                sb.Append(quote).Append(" On ")
                    .Append(spec.SentUtc.AddDays(-quoteDepth).ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture))
                    .Append(" a correspondent wrote:\n");
            }

            int sentences = 2 + (int)(Draw(spec.Ordinal, StreamBody + paragraph) % 4UL);
            for (int s = 0; s < sentences && sb.Length < spec.BodyBytes; s++)
            {
                if (quoteDepth > 0)
                {
                    sb.Append(quote).Append(' ');
                }

                int words = 6 + (int)(Draw(spec.Ordinal, StreamBody + (paragraph * 32) + s + 1) % 12UL);
                for (int w = 0; w < words; w++)
                {
                    if (w > 0)
                    {
                        sb.Append(' ');
                    }

                    sb.Append(Vocabulary[
                        (int)(Draw(spec.Ordinal, StreamBody + (paragraph * 512) + (s * 32) + w) % (ulong)Vocabulary.Length)]);
                }

                sb.Append(".\n");
            }

            sb.Append('\n');
            paragraph++;
        }

        // Exact length is the contract: the measurement correlates elapsed time against
        // bytes moved, so "roughly this big" would blunt the number the corpus exists for.
        return sb.ToString(0, spec.BodyBytes);
    }

    /// <summary>
    /// Walks ordinals <paramref name="from"/>..<paramref name="to"/> and counts what the
    /// plan actually produces. Realised counts, not apportioned ones: they are computed by
    /// describing every item, so what the report says is what the corpus will contain.
    /// </summary>
    public CorpusPlanReport Report(int from, int to)
    {
        if (from < 1 || to < from)
        {
            throw new ArgumentOutOfRangeException(nameof(to), "Empty ordinal range.");
        }

        var byFolder = new SortedDictionary<int, int>();
        var bySizeClass = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var byDateBand = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var withinDays = new SortedDictionary<int, int>();
        long totalBodyBytes = 0;
        long largeBodies = 0;
        long hugeBodies = 0;
        long bodyCapTrippers = 0;
        int unread = 0;
        int undated = 0;
        DateTime oldest = DateTime.MaxValue;
        DateTime newest = DateTime.MinValue;

        foreach (int mark in WindowDayMarks)
        {
            withinDays[mark] = 0;
        }

        for (int ordinal = from; ordinal <= to; ordinal++)
        {
            CorpusItemSpec spec = Describe(ordinal);
            byFolder[spec.FolderId] = byFolder.TryGetValue(spec.FolderId, out int f) ? f + 1 : 1;
            bySizeClass[spec.SizeClass] = bySizeClass.TryGetValue(spec.SizeClass, out int s) ? s + 1 : 1;
            byDateBand[spec.DateBand] = byDateBand.TryGetValue(spec.DateBand, out int d) ? d + 1 : 1;
            totalBodyBytes += spec.BodyBytes;

            // An undated item has no received instant to range, window or read, by definition -
            // it is counted, and every date statistic below is about the dated items alone.
            if (spec.IsUndated)
            {
                undated++;
                continue;
            }

            if (spec.BodyBytes >= LargeBodyBytes)
            {
                largeBodies++;
            }

            if (spec.BodyBytes >= HugeBodyBytes)
            {
                hugeBodies++;
            }

            if (spec.BodyBytes > OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap)
            {
                bodyCapTrippers++;
            }

            if (!spec.IsRead)
            {
                unread++;
            }

            if (spec.ReceivedUtc < oldest)
            {
                oldest = spec.ReceivedUtc;
            }

            if (spec.ReceivedUtc > newest)
            {
                newest = spec.ReceivedUtc;
            }

            foreach (int mark in WindowDayMarks)
            {
                if (spec.ReceivedUtc > _options.AnchorUtc.AddDays(-mark))
                {
                    withinDays[mark]++;
                }
            }
        }

        return new CorpusPlanReport(
            from, to, byFolder, bySizeClass, byDateBand, withinDays,
            totalBodyBytes, largeBodies, hugeBodies, bodyCapTrippers, oldest, newest, unread)
        {
            UndatedItems = undated,
        };
    }

    /// <summary>Outlook default-folder id for Sent Items - its dates behave differently.</summary>
    internal const int SentItemsFolderId = 5;

    /// <summary>Outlook default-folder id for Deleted Items.</summary>
    internal const int DeletedItemsFolderId = 3;

    /// <summary>Body length at which an item counts as a large quoted thread in the report.</summary>
    internal const int LargeBodyBytes = 24_000;

    /// <summary>Body length at which an item counts as a frame-budget monster in the report.</summary>
    internal const int HugeBodyBytes = 96_000;

    /// <summary>
    /// Day marks the report always counts, chosen to match the windows under measurement:
    /// the sweep's fallback window (7), the scan windows (30/60/90) and a year.
    /// </summary>
    internal static readonly int[] WindowDayMarks = { 1, 7, 30, 60, 90, 365 };

    /// <summary>
    /// The same marks, as the read-only list <see cref="CorpusFreshness"/> defaults to. A
    /// corpus that can no longer fill one of these windows can no longer answer the question
    /// that window was cut for, which is why the freshness check and the plan report count
    /// the SAME set: a check against a different set would pass while the measurement it
    /// guards was already empty.
    /// </summary>
    public static IReadOnlyList<int> MeasurementWindowDays { get; } = WindowDayMarks;

    /// <summary>
    /// The ordinal every throwaway PROBE item carries. Reserved at the top of the range so a
    /// real corpus can never collide with it, and used to build a DASL fragment selective
    /// enough to find one item in a folder holding tens of thousands - see
    /// <see cref="DaslSubjectFragment"/>.
    /// </summary>
    public const int ProbeOrdinal = int.MaxValue;

    // Independent hash streams. Each field draws from its own so changing one field's
    // derivation later cannot silently reshuffle the others.
    private const int StreamFolder = 1;
    private const int StreamSizeClass = 2;
    private const int StreamDateBand = 3;
    private const int StreamBodyBytes = 4;
    private const int StreamAgeSeconds = 5;
    private const int StreamTransport = 6;
    private const int StreamRead = 7;
    private const int StreamSubject = 1_000;
    private const int StreamBody = 100_000;

    private ulong Draw(int ordinal, int stream) => Draw(_options.Seed, ordinal, stream);

    /// <summary>
    /// SplitMix64 over (seed, ordinal, stream). Chosen over <c>System.Random</c> on
    /// purpose: <c>Random</c>'s sequence for a given seed is explicitly not a contract
    /// across framework versions, so a corpus rebuilt on a newer runtime could differ
    /// from the one a measurement was taken against. It is also stateless, which is what
    /// lets an interrupted build resume without replaying what it already produced.
    /// <para>
    /// Public so the T1 tier can pin the sequence itself. Without that, swapping this for
    /// <c>Random</c> would break the reproducibility of every corpus already measured
    /// against and no test would notice, because every other property here is a
    /// distribution and a different generator satisfies the same distributions.
    /// </para>
    /// </summary>
    public static ulong Draw(long seed, int ordinal, int stream)
    {
        unchecked
        {
            ulong x = (ulong)seed;
            x = Mix(x + (0x9E3779B97F4A7C15UL * (ulong)(uint)ordinal));
            x = Mix(x + (0xBF58476D1CE4E5B9UL * (ulong)(uint)stream));
            return Mix(x);
        }
    }

    private static ulong Mix(ulong z)
    {
        unchecked
        {
            z += 0x9E3779B97F4A7C15UL;
            z = (z ^ (z >> 30)) * 0xBF58476D1CE4E5B9UL;
            z = (z ^ (z >> 27)) * 0x94D049BB133111EBUL;
            return z ^ (z >> 31);
        }
    }

    private static T PickWeighted<T>(IReadOnlyList<T> items, Func<T, int> weight, int total, ulong draw)
    {
        int target = (int)(draw % (ulong)total);
        int running = 0;
        foreach (T item in items)
        {
            running += weight(item);
            if (target < running)
            {
                return item;
            }
        }

        return items[items.Count - 1]; // unreachable while the weights sum to total
    }

    private static int SumWeights(IEnumerable<int> weights, string what)
    {
        int total = 0;
        foreach (int w in weights)
        {
            if (w < 0)
            {
                throw new ArgumentException($"Negative weight in {what}.");
            }

            total += w;
        }

        if (total <= 0)
        {
            throw new ArgumentException($"The {what} must carry at least one positive weight.");
        }

        return total;
    }
}

/// <summary>
/// What a plan produces over an ordinal range, computed by describing every item in it.
/// This is the sheet a measurement is read against: it says how many items a 7-day and a
/// 60-day window should select before anything is built.
/// </summary>
/// <param name="FromOrdinal">First ordinal covered.</param>
/// <param name="ToOrdinal">Last ordinal covered.</param>
/// <param name="ByFolderId">Item count per Outlook default-folder id.</param>
/// <param name="BySizeClass">Item count per size class.</param>
/// <param name="ByDateBand">Item count per age band.</param>
/// <param name="WithinDays">Item count newer than N days before the anchor, for the marks a measurement uses.</param>
/// <param name="TotalBodyBytes">Sum of all body lengths - the lower bound on what the PST will hold.</param>
/// <param name="BodiesAtLeast24Kb">Items whose body is 24 KB or larger (the quoted-thread population).</param>
/// <param name="BodiesAtLeast96Kb">Items whose body is 96 KB or larger (the frame-budget population).</param>
/// <param name="BodiesOverSweepBodyCap">
/// Items whose body exceeds <see cref="OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap"/>,
/// so a sweep that reaches them must cut them and say so. The expected value of the
/// sweep's <c>itemsBodyCapped</c> counter, if the sweep window selects the whole corpus.
/// </param>
/// <param name="OldestReceivedUtc">Oldest intended received instant.</param>
/// <param name="NewestReceivedUtc">Newest intended received instant.</param>
/// <param name="UnreadItems">
/// Items the plan wants left UNREAD. Reported because it is the population an unread-only
/// filter is measured against, and because it is the population a build has to be checked
/// against: the first real build queued 5 532 of 40 000 items for delivery, and the plan's
/// unread count for that shape is the number a diagnosis has to match or rule out. See
/// <see cref="CorpusCensus"/>, which is where that comparison is actually made.
/// </param>
public sealed record CorpusPlanReport(
    int FromOrdinal,
    int ToOrdinal,
    IReadOnlyDictionary<int, int> ByFolderId,
    IReadOnlyDictionary<string, int> BySizeClass,
    IReadOnlyDictionary<string, int> ByDateBand,
    IReadOnlyDictionary<int, int> WithinDays,
    long TotalBodyBytes,
    long BodiesAtLeast24Kb,
    long BodiesAtLeast96Kb,
    long BodiesOverSweepBodyCap,
    DateTime OldestReceivedUtc,
    DateTime NewestReceivedUtc,
    int UnreadItems)
{
    /// <summary>Number of items covered.</summary>
    public int ItemCount => ToOrdinal - FromOrdinal + 1;

    /// <summary>
    /// Items with no received date (<see cref="CorpusItemSpec.IsUndated"/>) - only ever a fixture
    /// population's. They are in the folder, size and body counts, and in NONE of the date
    /// statistics: the received range, the windows and the unread count are the dated items'.
    /// </summary>
    public int UndatedItems { get; init; }

    /// <summary>Mean body length in bytes.</summary>
    public long MeanBodyBytes => ItemCount == 0 ? 0 : TotalBodyBytes / ItemCount;
}
