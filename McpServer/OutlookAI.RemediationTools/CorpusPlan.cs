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
/// One age band: between MinDaysAgo and MaxDaysAgo before the anchor. With bands, how many items a 7-day
/// and a 60-day window should select is a number of the plan that can be read off before an item exists.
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
/// Everything that decides what the corpus is. Two runs with an equal <see cref="ShapeKey"/> describe
/// byte-identical items, which is what lets a measurement be repeated after a VM rollback.
/// <para>
/// <see cref="AnchorUtc"/> is a required parameter and never "now": a corpus anchored on the wall clock
/// would drift every time it was extended or rebuilt, and the same seed would stop meaning the same corpus.
/// </para>
/// </summary>
/// <param name="CorpusId">Short identifier embedded in every subject; distinguishes corpora within one store.</param>
/// <param name="Seed">The only source of randomness. Same seed, same corpus.</param>
/// <param name="AnchorUtc">The instant ages are measured back from. Never the current time.</param>
public sealed record CorpusPlanOptions(string CorpusId, long Seed, DateTime AnchorUtc)
{
    /// <summary>
    /// Default body-size mixture: mostly small mail, with a tail. The sweep's body cap and the response's frame
    /// budget are both sized against quoted threads of tens of KB and the occasional one of a few hundred KB,
    /// which a uniform corpus never produces.
    /// <para>
    /// The top class runs past <see cref="OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap"/> (500 000
    /// characters), so that about a quarter of it trips the per-item body cap. Without that a corpus could not
    /// show what capping costs, or that the <c>itemsBodyCapped</c> counter works.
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
    /// Default age mixture. The first three bands are cut at the 1-day, 7-day and 60-day marks the freshness
    /// sweep is measured on, so the expected selection of each window is a sum of band counts.
    /// </summary>
    public static IReadOnlyList<CorpusDateBand> DefaultDateBands { get; } = new[]
    {
        new CorpusDateBand("last-24h", 2, 0, 1),
        new CorpusDateBand("1d-7d", 6, 1, 7),
        new CorpusDateBand("7d-60d", 17, 7, 60),
        new CorpusDateBand("60d-1y", 30, 60, 365),
        new CorpusDateBand("1y-4y", 45, 365, 1_460),
    };

    /// <summary>Default folder mixture across the four folders the freshness sweep covers.</summary>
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
    /// The curated fixture population this plan describes, or null for the measurement corpus. Null leaves the
    /// mixture, every item's description and the shape key as they are without populations, so a corpus is made
    /// again by its id, seed, anchor and count alone. See <see cref="CorpusPopulation"/>.
    /// </summary>
    public CorpusPopulationKind? Population { get; init; }

    /// <summary>
    /// Who a population's mailbox belongs to, derived from the store it is built into - see
    /// <see cref="CorpusMailboxOwner.ForStore"/>. Required with <see cref="Population"/>, ignored without it.
    /// </summary>
    public CorpusMailboxOwner? Owner { get; init; }

    /// <summary>
    /// Whether a population carries its appointments, contacts and tasks as items the store itself must hold
    /// undated. Off, and no command sets it: a PST gives every one of those kinds a
    /// <c>PR_MESSAGE_DELIVERY_TIME</c> when it is saved, and Outlook refuses to remove it (Office LTSC 2024).
    /// The indexed guest has the same items through <see cref="IncludeAllKinds"/>.
    /// <para>
    /// Not part of <see cref="ShapeKey"/>. The undated items are a population's last ordinals and every other
    /// item's description is the same either way, so a population without them is a prefix of one with them,
    /// and one can be extended or torn down as the other.
    /// </para>
    /// </summary>
    public bool IncludeUndatedItems { get; init; }

    /// <summary>
    /// Whether a hub or bystander population carries all three non-mail kinds - the hub four appointments,
    /// four contacts and four tasks, the bystander fourteen of each - each with the date the index can be held
    /// to:
    /// <list type="bullet">
    /// <item><description>a contact keeps the delivery time a PST gives it and Outlook will not remove; the
    /// index gives a contact no <c>System.Message.DateReceived</c> (Office LTSC 2024), so the contacts are the
    /// undated rows <c>LiveOrderKeyCollationTests</c> measure;</description></item>
    /// <item><description>an appointment and a task, which the index dates, are dated by the plan: their
    /// delivery time is written after the first save, like mail's, to an instant older than every dated item
    /// of the population (<see cref="CorpusPopulation.PlannedDeliveryUtc"/>). So neither ever becomes the newest
    /// row that a frontier, a "most recent" read or a date window sees, and where each sorts follows from the
    /// seed and the anchor and not from when the build ran. The build reads every one back from the store, and
    /// <c>corpus-indexed</c> holds the index to the same instant.</description></item>
    /// </list>
    /// Part of <see cref="ShapeKey"/> (<see cref="AllKindsShapeKeyMarker"/>), because the appointments and tasks
    /// carry a date <see cref="IncludeUndatedItems"/> does not give them. Exclusive with that option, and
    /// refused for the identity population, which carries no undated item.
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
    /// A stable digest of everything except the item count, so a resumed or extended run can prove it is adding
    /// to the same corpus. The count is left out because item N's description never depends on how many items
    /// were asked for, which makes "build 20,000 more" an addition (see <see cref="CorpusPlan.Describe"/>).
    /// <para>
    /// A population appends its kind, its format version and its owner, so its manifest can never be continued
    /// as a corpus's or as another store's population. One that carries all three non-mail kinds appends
    /// <see cref="AllKindsShapeKeyMarker"/> after that.
    /// </para>
    /// </summary>
    public string ShapeKey => BaseShapeKey
        + (Population == null || Owner == null
            ? string.Empty
            : CorpusPopulation.ShapeKeySuffixFor(Population.Value, Owner)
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
/// What kind of Outlook item a planned item is. Everything the measurement corpus builds is <see cref="Mail"/>.
/// The other kinds exist only in a fixture population, and the plan gives them no received date; the
/// appointments and tasks of an all-kinds population get a planned delivery time
/// (<see cref="CorpusUndatedDetail.DeliveryUtc"/>).
/// <para>
/// <b>Why a population has them.</b> The index tier sorts by <c>System.Message.DateReceived DESC</c>, and a
/// store-scoped search admits every item class. So where the Windows Search provider sorts a row without a
/// received date decides whether such rows can crowd real mail out of a <c>TOP n</c>.
/// <c>LiveOrderKeyCollationTests</c> measure that, and on a store with dated mail only they would measure
/// nothing.
/// </para>
/// </summary>
public enum CorpusItemKind
{
    /// <summary>
    /// Mail, placed in its folder with the verified placement rung and dated with the verified date rung.
    /// </summary>
    Mail = 0,

    // There is no unsent draft here, and 1 is left out. Outlook files a new unsent item in the profile's
    // default store's Drafts on its first save, whichever store's folder made it, and a population is never
    // built into the default store: making a draft in one would write into another store first. None of the
    // kinds below is ever unsent, and the undated probe proves per kind that its save stays in the target store
    // before any is built.

    /// <summary>
    /// A plain appointment in the Calendar: no attendees, so never a meeting and never sent; no reminder.
    /// </summary>
    Appointment = 2,

    /// <summary>A contact in Contacts, with no e-mail address.</summary>
    Contact = 3,

    /// <summary>A task in Tasks, with no due date and no reminder.</summary>
    Task = 4,
}

/// <summary>
/// Where a population's undated items must be undated. It decides what the write path does, what the probe and
/// the read-back require, and what <c>corpus-indexed</c> reports. See
/// <see cref="CorpusPopulation.UndatedCriterion"/>.
/// </summary>
public enum CorpusUndatedCriterion
{
    /// <summary>The population carries no undated item.</summary>
    None = 0,

    /// <summary>
    /// In the store: no <c>PR_MESSAGE_DELIVERY_TIME</c>, removed after the first save and checked by the probe
    /// and the read-back (<see cref="CorpusPlanOptions.IncludeUndatedItems"/>). A PST refuses the removal for
    /// every kind.
    /// </summary>
    StoreHoldsNoDate = 1,

    /// <summary>
    /// Held to the index, kind by kind (<see cref="CorpusPlanOptions.IncludeAllKinds"/>). A contact is undated
    /// in the index although the store gives it a delivery time Outlook will not remove: nothing tries to
    /// remove it, the probe and the read-back do not ask for its absence, and <c>corpus-indexed</c> checks the
    /// index's own column. An appointment and a task get a planned delivery time written after their first save
    /// (<see cref="CorpusUndatedDetail.DeliveryUtc"/>), the build reads it back from the store, and the index
    /// must date them at that instant.
    /// </summary>
    IndexDatesAsPlanned = 2,
}

/// <summary>What each <see cref="CorpusUndatedCriterion"/> asks of the store. Pure.</summary>
public static class CorpusUndatedCriteria
{
    /// <summary>
    /// Whether the store must hold no delivery time on an undated item. Only under
    /// <see cref="CorpusUndatedCriterion.StoreHoldsNoDate"/>, whose write path removes it.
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

    /// <summary>
    /// Outlook default-folder id for Drafts. No kind lives there; see <see cref="CorpusItemKind"/>.
    /// </summary>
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
/// Intended PR_MESSAGE_DELIVERY_TIME. An undated item (<see cref="IsUndated"/>) has none, and this is
/// <see cref="UndatedInstant"/>: <see cref="DateTime.MinValue"/>, so that a consumer that forgets to skip
/// undated items fails loudly or counts them out of every window, never silently in.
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

    /// <summary>Whether the plan gives the item no received date: every kind but mail.</summary>
    public bool IsUndated => CorpusItemKinds.IsUndated(Kind);
}

/// <summary>
/// Whether a subject belongs to a corpus item, and whether this build owns it. An item under the other tag is
/// its own answer, so that it is reported and not silently passed over.
/// </summary>
public enum CorpusSubjectKind
{
    /// <summary>Not an item of the corpus being asked about.</summary>
    NotCorpus = 0,

    /// <summary>An item carrying <see cref="CorpusPlan.SubjectTag"/> - one this build owns.</summary>
    Current = 1,

    /// <summary>
    /// An item carrying <see cref="CorpusPlan.LegacySubjectTag"/>, the live tier's artifact tag, in front of a
    /// corpus item's own tag. Recognised so it can be reported; never deletable by this build.
    /// </summary>
    Legacy = 2,
}

/// <summary>
/// The pure half of the corpus generator: given a seed and a shape it says what item number N is, with no
/// clock, no COM and no I/O. Everything T1 can pin about the corpus is here; <see cref="ComCorpusMailbox"/>
/// only carries these descriptions into a PST.
/// <para>
/// <b>Determinism.</b> Every field is derived by hashing (seed, ordinal, field). There is no generator state
/// and no <c>Random</c>, whose sequence for a given seed is no contract across framework versions. So items
/// come out identical in any order and over any number of interrupted runs, and item N does not change when the
/// requested count changes.
/// </para>
/// </summary>
public sealed class CorpusPlan
{
    /// <summary>
    /// The tag every corpus item carries. It is not the live tier's artifact tag
    /// (<c>LiveOutlookTestMailer.SubjectTag</c> in the test project).
    /// <para>
    /// <b>Why they differ.</b> The live tier's sweep after a run walks the test mailbox, counts subjects that
    /// carry the artifact tag and deletes what it finds. Under that tag the corpus would be one sweep away from
    /// deletion, through the tested helpers and inside the safety rules. With its own tag a corpus item cannot
    /// match an artifact sweep, whatever the configuration says.
    /// </para>
    /// <para>
    /// What has to hold is about the fragment without brackets: the sweep counts with a DASL
    /// <c>LIKE '%OutlookAI-McpTest%'</c> prefilter and then a <c>Contains</c> on the same text. So no corpus
    /// subject may contain the live sweep's fragment (<c>LiveArtifactSweep.TagText</c>), and no artifact
    /// subject may contain <see cref="DaslCountFragment"/>. T1's <c>CorpusTagSeparationTests</c> holds both
    /// directions.
    /// </para>
    /// </summary>
    public const string SubjectTag = "[OutlookAI-Corpus]";

    /// <summary>
    /// The live tier's artifact tag, which an old corpus can carry in place of <see cref="SubjectTag"/>. A
    /// literal and not a reference to the live tier's constant: it says what sits in such a PST, and must not
    /// move when the artifact tag does.
    /// <para>
    /// It is here so that such a corpus is recognised. Without it a census reports every ordinal missing and a
    /// teardown refuses each id one at a time, and neither says the real reason. <see cref="ClassifySubject"/>
    /// names the case; <see cref="TryParseOrdinal"/>, and so every delete predicate, still says no to it.
    /// </para>
    /// </summary>
    public const string LegacySubjectTag = "[OutlookAI-McpTest]";

    /// <summary>Opening delimiter of the corpus tag: <c>[OutlookAI-Corpus:&lt;id&gt;#&lt;ordinal&gt;]</c>.</summary>
    public const string CorpusTagOpen = "[OutlookAI-Corpus:";

    /// <summary>
    /// Bracket-free fragment for a DASL LIKE prefilter. It selects every corpus item and possibly more, so a
    /// LIKE count of zero proves a corpus count of zero; the test that decides per item is the ordinal
    /// <see cref="TryParseOrdinal"/> on the re-read subject.
    /// </summary>
    public const string DaslCountFragment = "OutlookAI-Corpus";

    /// <summary>
    /// A bracket-free DASL LIKE fragment selecting one ordinal of one corpus:
    /// <c>OutlookAI-Corpus:&lt;id&gt;#&lt;ordinal&gt;</c>. Without the tag's brackets, because a <c>[</c> in a
    /// LIKE pattern opens a character class that matches far more than the tag.
    /// <para>
    /// A fragment for the whole corpus is of no use to find one item: in a folder that holds tens of thousands
    /// of corpus items a probe would walk them all, reach its row cap and not find its own.
    /// </para>
    /// <para>
    /// An id containing <c>_</c> makes this select more than the one, because <c>_</c> is DASL's
    /// single-character wildcard. That is safe: every caller checks the row's EntryID, and this fragment is
    /// only used to read.
    /// </para>
    /// </summary>
    public static string DaslSubjectFragment(string corpusId, int ordinal)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(corpusId);
        // D7, because BuildSubject renders an ordinal that way. Unpadded it would match nothing below 1 000
        // 000.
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
            // The id lands inside the subject tag that teardown matches ordinally, so it must not contain a
            // delimiter of that tag or a DASL wildcard other than the underscore.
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
    /// The item count a population fixes, or null for the measurement corpus, whose count is the caller's to
    /// choose. A population's count is part of its structure - which ordinal is threaded, which carries which
    /// attachment - so asking for another one is an error, not an extension.
    /// </summary>
    public int? FixedItemCount => _population?.ItemCount;

    /// <summary>
    /// Everything item <paramref name="ordinal"/> carries beyond subject, body, dates and read state - sender,
    /// recipients, attachments, conversation - or null for a measurement-corpus item and for an undated one.
    /// </summary>
    public CorpusItemEnrichment? Enrich(int ordinal) => _population?.Enrich(ordinal);

    /// <summary>
    /// What an undated population item carries beyond subject and body - an appointment's hour, a contact's
    /// name - or null for every dated item and for every measurement-corpus item.
    /// </summary>
    public CorpusUndatedDetail? UndatedDetail(int ordinal) => _population?.UndatedDetail(ordinal);

    /// <summary>
    /// A readable name for a folder id: a population's own subfolder as its store-relative path, an Outlook
    /// default folder by its English name, anything else by number.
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
    /// What item <paramref name="ordinal"/> is. Depends only on the seed, the ordinal and the shape, never on
    /// the count, the clock, or what has been built.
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

        // Age in whole seconds inside the band, so two items in the same band are almost never simultaneous and
        // an ORDER BY on the received date is well defined.
        long bandSeconds = (long)(band.MaxDaysAgo - band.MinDaysAgo) * 86_400L;
        long ageSeconds = ((long)band.MinDaysAgo * 86_400L)
            + (long)(Draw(ordinal, StreamAgeSeconds) % (ulong)bandSeconds);
        DateTime receivedUtc = DateTime.SpecifyKind(_options.AnchorUtc, DateTimeKind.Utc).AddSeconds(-ageSeconds);

        // A sent item is its own origin, so its submit time equals its delivery time. Elsewhere the submit time
        // precedes delivery by a transport delay, as in real mail. The freshness sweep's filter reads both
        // dates.
        bool isSentFolder = folder.FolderId == SentItemsFolderId;
        int transportSeconds = isSentFolder ? 0 : (int)(Draw(ordinal, StreamTransport) % 600UL);
        DateTime sentUtc = receivedUtc.AddSeconds(-transportSeconds);

        // Sent and deleted mail is read; a minority of Inbox and Junk mail stays unread, so an unread-only
        // filter selects another set.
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
    /// The subject of item <paramref name="ordinal"/>: the corpus tag, then the per-item tag with the id and
    /// the zero-padded ordinal, then readable words. Both tags are fixed text that an ordinal Contains finds
    /// also when a mail client puts "RE:" in front.
    /// <para>
    /// Neither tag contains the live sweep's fragment (<c>LiveArtifactSweep.TagText</c>), which keeps a corpus
    /// item invisible to the live tier's artifact sweep.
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
    /// Reads the ordinal back out of a subject, ordinally and with no pattern matching of any kind: a teardown
    /// rests on this parse, and in a wildcard pattern the tag's own brackets are a character class that matches
    /// nearly every subject. False unless the subject carries <see cref="SubjectTag"/> and a per-item tag whose
    /// id matches exactly.
    /// <para>
    /// False too for a subject carrying <see cref="LegacySubjectTag"/>, which keeps every delete predicate
    /// closed against a corpus this build does not own. <see cref="ClassifySubject"/> tells that case from "not
    /// a corpus item".
    /// </para>
    /// </summary>
    public static bool TryParseOrdinal(string? subject, string? corpusId, out int ordinal)
        => ClassifySubject(subject, corpusId, out ordinal) == CorpusSubjectKind.Current;

    /// <summary>
    /// Says whether a subject is a corpus item's and under which tag, and reads its ordinal out either way.
    /// Ordinal string operations only, no pattern matching of any kind.
    /// <para>
    /// The per-item tag is the same under both, so the fixed tag in front of it tells them apart:
    /// <see cref="SubjectTag"/> for a corpus this build owns, <see cref="LegacySubjectTag"/> for one it does not.
    /// A subject that carries both is current, because this build wrote the current tag.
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
    /// The body of an item, exactly <see cref="CorpusItemSpec.BodyBytes"/> ASCII characters long. Larger bodies
    /// are a quoted reply chain, the shape a real long thread has and the one the sweep's body cap is sized
    /// against.
    /// </summary>
    public string BuildBody(CorpusItemSpec spec)
    {
        ArgumentNullException.ThrowIfNull(spec);
        if (_population != null)
        {
            // A population body is written text, not a byte count to fill, and its description carries its
            // exact length.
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

        // The length is exact because the measurement sets elapsed time against bytes moved.
        return sb.ToString(0, spec.BodyBytes);
    }

    /// <summary>
    /// Walks ordinals <paramref name="from"/>..<paramref name="to"/> and counts what the plan produces, by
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

            // An undated item is counted, and every statistic below is about the dated items alone.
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

    /// <summary>
    /// Body length at which an item counts as one that strains the frame budget in the report.
    /// </summary>
    internal const int HugeBodyBytes = 96_000;

    /// <summary>
    /// Day marks the report always counts: a day, the sweep's fallback window (7), the scan windows (30, 60,
    /// 90) and a year.
    /// </summary>
    internal static readonly int[] WindowDayMarks = { 1, 7, 30, 60, 90, 365 };

    /// <summary>
    /// The same marks, as the read-only list <see cref="CorpusFreshness"/> defaults to. The freshness check and
    /// the plan report count the same set, because a check against another set would pass while the window a
    /// measurement uses was already empty.
    /// </summary>
    public static IReadOnlyList<int> MeasurementWindowDays { get; } = WindowDayMarks;

    /// <summary>
    /// The ordinal every throwaway probe item carries. Reserved at the top of the range so a real corpus never
    /// collides with it, and used for a DASL fragment that finds one item in a folder holding tens of thousands
    /// - see <see cref="DaslSubjectFragment"/>.
    /// </summary>
    public const int ProbeOrdinal = int.MaxValue;

    // Independent hash streams. Each field draws from its own, so a change to how one field is derived cannot
    // reshuffle the others.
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
    /// SplitMix64 over (seed, ordinal, stream), and not <c>System.Random</c>, whose sequence for a given seed
    /// is no contract across framework versions: a corpus rebuilt on a newer runtime could differ from the one
    /// a measurement was taken against. It has no state, which lets an interrupted build resume without
    /// replaying what it produced.
    /// <para>
    /// Public so T1 can pin the sequence itself. Another generator would give the same distributions, which is
    /// all the other tests see, and change every corpus.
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
/// What a plan produces over an ordinal range, computed by describing every item in it: the sheet a
/// measurement is read against, which says how many items a 7-day and a 60-day window should select before
/// anything is built.
/// </summary>
/// <param name="FromOrdinal">First ordinal covered.</param>
/// <param name="ToOrdinal">Last ordinal covered.</param>
/// <param name="ByFolderId">Item count per Outlook default-folder id.</param>
/// <param name="BySizeClass">Item count per size class.</param>
/// <param name="ByDateBand">Item count per age band.</param>
/// <param name="WithinDays">Item count newer than N days before the anchor, for the marks a measurement uses.</param>
/// <param name="TotalBodyBytes">Sum of all body lengths: the lower bound on what the PST will hold.</param>
/// <param name="BodiesAtLeast24Kb">Items whose body is 24 KB or larger (the quoted-thread population).</param>
/// <param name="BodiesAtLeast96Kb">Items whose body is 96 KB or larger (the frame-budget population).</param>
/// <param name="BodiesOverSweepBodyCap">
/// Items whose body exceeds <see cref="OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap"/>, so a
/// sweep that reaches them must cut them and say so: what the sweep's <c>itemsBodyCapped</c> counter
/// should be when its window selects the whole corpus.
/// </param>
/// <param name="OldestReceivedUtc">Oldest intended received instant.</param>
/// <param name="NewestReceivedUtc">Newest intended received instant.</param>
/// <param name="UnreadItems">
/// Items the plan wants left unread: what an unread-only filter should select, and what
/// <see cref="CorpusCensus"/> compares stray Outbox items with.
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
    /// Items with no received date (<see cref="CorpusItemSpec.IsUndated"/>), which only a fixture population
    /// has. They are in the folder, size and body counts and in none of the date statistics: the received
    /// range, the windows and the unread count are the dated items'.
    /// </summary>
    public int UndatedItems { get; init; }

    /// <summary>Mean body length in bytes.</summary>
    public long MeanBodyBytes => ItemCount == 0 ? 0 : TotalBodyBytes / ItemCount;
}
