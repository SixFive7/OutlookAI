// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>
/// Parsed command line for the corpus commands. Its own parser rather than the console's
/// shared one because <c>--allow-store</c> is REPEATABLE: the allowlist is the guard that
/// decides whether tens of thousands of items may be written into a mailbox, and squeezing
/// several store names into one comma-separated value would put a delimiter inside a name
/// that users are free to put commas in.
/// </summary>
public sealed class CorpusOptions
{
    private CorpusOptions()
    {
    }

    /// <summary>Target store display name.</summary>
    public string? Store { get; private set; }

    /// <summary>Stores the caller explicitly permits writing to.</summary>
    public List<string> AllowStores { get; } = new();

    /// <summary>Corpus id embedded in every subject.</summary>
    public string? CorpusId { get; private set; }

    /// <summary>Generator seed.</summary>
    public long Seed { get; private set; }

    /// <summary>Whether a seed was given at all.</summary>
    public bool HasSeed { get; private set; }

    /// <summary>The instant ages are measured back from.</summary>
    public DateTime? AnchorUtc { get; private set; }

    /// <summary>How many items the corpus should hold in total.</summary>
    public int Count { get; private set; }

    /// <summary>Manifest path.</summary>
    public string? ManifestPath { get; private set; }

    /// <summary>Report progress every N items.</summary>
    public int ProgressEvery { get; private set; } = 250;

    /// <summary>
    /// Where <c>corpus-reanchor</c> should move the corpus's newest edge to. <c>now</c> is
    /// accepted and is what an operator wants after restoring a checkpoint; a literal date is
    /// accepted so a re-anchor can be reproduced exactly.
    /// </summary>
    public DateTime? ToUtc { get; private set; }

    /// <summary>Whether a re-anchor may move the corpus BACKWARDS in time.</summary>
    public bool AllowBackwards { get; private set; }

    /// <summary>
    /// Runs the RETIRED <c>corpus-reanchor</c> anyway, for the one purpose it is still kept
    /// for: diagnosing why its date writes do not land on already-delivered items.
    /// <para>
    /// It is deliberately not called <c>--force</c> or <c>--yes</c>. A flag whose name is a
    /// reason means any use of it is self-declaring in a console log, and there is no reading
    /// of "diagnose write path" under which somebody is doing routine maintenance. The
    /// retirement notice is printed either way.
    /// </para>
    /// </summary>
    public bool DiagnoseWritePath { get; private set; }

    /// <summary>
    /// The windows a freshness check judges the corpus against, in days. Repeatable, and
    /// empty means <see cref="CorpusPlan.MeasurementWindowDays"/> - a caller that names its
    /// own set is saying which questions it actually asks.
    /// </summary>
    public List<int> Windows { get; } = new();

    /// <summary>Build even when no date-write method verified.</summary>
    public bool AllowUndated { get; private set; }

    /// <summary>
    /// Build even when no placement method put items in the folders the plan names, so every
    /// item is filed as a draft. There is no equivalent override for the store or profile
    /// guards, and deliberately so: this one costs a measurement, those cost real mail.
    /// </summary>
    public bool AllowDraftsPlacement { get; private set; }

    /// <summary>Actually write; without it every command dry-runs, as the rest of this console does.</summary>
    public bool Execute { get; private set; }

    /// <summary>
    /// Build a curated fixture POPULATION rather than the measurement corpus - <c>hub</c>,
    /// <c>bystander</c> or <c>identity</c>. The population is addressed to the owner of
    /// <see cref="Store"/>, so a population plan needs <c>--store</c> even for the pure commands,
    /// and its item count is fixed by the kind. See <see cref="CorpusPopulation"/>.
    /// </summary>
    public CorpusPopulationKind? Population { get; private set; }

    /// <summary>
    /// How long <c>corpus-indexed</c> keeps asking the index before it gives up, in seconds. Zero -
    /// the default - asks once. The indexer takes a freshly built population in over minutes, and
    /// only while Outlook runs.
    /// </summary>
    public int WaitSeconds { get; private set; }

    /// <summary>
    /// With <c>corpus-probe</c>: hold each UNDATED probe item for up to this many seconds, until the
    /// Windows Search index has a row for it, and print the index's own columns for it - the
    /// product's ORDER BY keys and every date the index carries - before the probe deletes it as
    /// usual. Zero, the default, holds nothing. What it answers is whether the index dates an
    /// appointment, a contact or a task (<see cref="CorpusUndatedIndex"/>); the index only takes an
    /// item in while a NOT elevated Outlook runs on the profile that mounts the store.
    /// </summary>
    public int UndatedIndexWaitSeconds { get; private set; }

    /// <summary>
    /// <c>--undated-contacts</c>: the hub or bystander population with its undated CONTACTS - the
    /// indexed guest's populations since 2026-10-03 (Q98 (f); <see cref="CorpusPlanOptions.IncludeUndatedContacts"/>).
    /// Part of the shape key, so every verb that reads such a population's manifest - teardown,
    /// census, reindex, the index wait - needs it too, and a verb without it is refused as another
    /// population. Needs <c>--population hub</c> or <c>bystander</c>.
    /// </summary>
    public bool UndatedContacts { get; private set; }

    /// <summary>
    /// <c>--all-kinds</c>: the hub or bystander population with ALL THREE non-mail kinds the indexed guest's
    /// way - decided 2026-10-03 (D62 (b); <see cref="CorpusPlanOptions.IncludeAllKinds"/>): the contacts
    /// undated in the index, the appointments and tasks dated at planned instants older than every mail
    /// item. Part of the shape key like <c>--undated-contacts</c>, and exclusive with it. Needs
    /// <c>--population hub</c> or <c>bystander</c>.
    /// </summary>
    public bool AllKinds { get; private set; }

    /// <summary>Parses the arguments after the command word. Throws on anything unrecognised.</summary>
    public static CorpusOptions Parse(IEnumerable<string> args)
    {
        ArgumentNullException.ThrowIfNull(args);
        var options = new CorpusOptions();
        string? pending = null;
        foreach (string arg in args)
        {
            if (arg.StartsWith("--", StringComparison.Ordinal))
            {
                if (pending != null)
                {
                    options.SetFlag(pending);
                }

                pending = arg.Substring(2);
                continue;
            }

            if (pending == null)
            {
                throw new ArgumentException($"Unexpected argument '{arg}'.");
            }

            options.SetValue(pending, arg);
            pending = null;
        }

        if (pending != null)
        {
            options.SetFlag(pending);
        }

        return options;
    }

    /// <summary>Builds the plan options these arguments describe. Throws when one is missing.</summary>
    public CorpusPlanOptions ToPlanOptions()
    {
        if (string.IsNullOrWhiteSpace(CorpusId))
        {
            throw new ArgumentException("--corpus-id <id> is required.");
        }

        if (!HasSeed)
        {
            throw new ArgumentException("--seed <integer> is required - a corpus with no seed is not reproducible.");
        }

        if (AnchorUtc == null)
        {
            throw new ArgumentException(
                "--anchor <yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ> is required. It is deliberately not defaulted to "
                + "today: an anchor taken from the clock would move every time the corpus was rebuilt, and the "
                + "same seed would stop meaning the same corpus.");
        }

        if (Population == null)
        {
            if (UndatedContacts || AllKinds)
            {
                throw new ArgumentException(
                    (AllKinds ? "--all-kinds" : "--undated-contacts")
                    + " needs --population hub or bystander: the measurement corpus carries no undated item.");
            }

            return new CorpusPlanOptions(CorpusId!, Seed, AnchorUtc.Value);
        }

        if (string.IsNullOrWhiteSpace(Store))
        {
            throw new ArgumentException(
                "--store <display name> is required with --population, even for a command that never opens the store: "
                + "every population item is addressed to or sent from the store's owner, so the store is part of "
                + "what the population IS.");
        }

        return new CorpusPlanOptions(CorpusId!, Seed, AnchorUtc.Value)
        {
            Population = Population,
            Owner = CorpusMailboxOwner.ForStore(Store!),
            IncludeUndatedContacts = UndatedContacts,
            IncludeAllKinds = AllKinds,
        };
    }

    private void SetFlag(string name)
    {
        switch (name.ToLowerInvariant())
        {
            case "allow-undated":
                AllowUndated = true;
                break;
            case "undated-contacts":
                UndatedContacts = true;
                break;
            case "all-kinds":
                AllKinds = true;
                break;
            case "allow-drafts-placement":
                AllowDraftsPlacement = true;
                break;
            case "allow-backwards":
                AllowBackwards = true;
                break;
            case "diagnose-write-path":
                DiagnoseWritePath = true;
                break;
            case "execute":
                Execute = true;
                break;
            default:
                throw new ArgumentException($"--{name} needs a value.");
        }
    }

    private void SetValue(string name, string value)
    {
        switch (name.ToLowerInvariant())
        {
            case "store":
                Store = value;
                break;
            case "allow-store":
                AllowStores.Add(value);
                break;
            case "corpus-id":
                CorpusId = value;
                break;
            case "seed":
                Seed = long.Parse(value, CultureInfo.InvariantCulture);
                HasSeed = true;
                break;
            case "anchor":
                AnchorUtc = ParseAnchor(value);
                break;
            case "count":
                Count = int.Parse(value, CultureInfo.InvariantCulture);
                break;
            case "manifest":
                ManifestPath = value;
                break;
            case "progress-every":
                ProgressEvery = Math.Max(1, int.Parse(value, CultureInfo.InvariantCulture));
                break;
            case "to":
                ToUtc = string.Equals(value, "now", StringComparison.OrdinalIgnoreCase)
                    ? DateTime.UtcNow
                    : ParseAnchor(value);
                break;
            case "window":
                Windows.Add(int.Parse(value, CultureInfo.InvariantCulture));
                break;
            case "wait-seconds":
                WaitSeconds = Math.Max(0, int.Parse(value, CultureInfo.InvariantCulture));
                break;
            case "undated-index-wait":
                UndatedIndexWaitSeconds = Math.Max(0, int.Parse(value, CultureInfo.InvariantCulture));
                break;
            case "population":
                if (!CorpusPopulation.TryParseKind(value, out CorpusPopulationKind kind))
                {
                    throw new ArgumentException($"--population '{value}' is not one of hub, bystander or identity.");
                }

                Population = kind;
                break;
            default:
                throw new ArgumentException($"Unknown option --{name}.");
        }
    }

    /// <summary>
    /// Reads the anchor as UTC under the INVARIANT culture. Both properties matter: a
    /// machine-locale parse would read 2026-05-09 as 9 May here and 5 September elsewhere -
    /// the exact defect that once blew this project's sweep budget - and a local-time anchor
    /// would move the whole corpus when the VM's time zone or DST changed.
    /// </summary>
    public static DateTime ParseAnchor(string value)
    {
        if (!DateTime.TryParse(
                value,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal,
                out DateTime parsed))
        {
            throw new ArgumentException($"--anchor '{value}' is not a date. Use yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ.");
        }

        return DateTime.SpecifyKind(parsed, DateTimeKind.Utc);
    }
}

/// <summary>
/// The corpus commands of the operator console. Each one prints what it decided before it
/// does anything, and each writes only after <c>--execute</c>, which is the same discipline
/// the incident-remediation commands beside them keep.
/// </summary>
public static class CorpusCommands
{
    /// <summary>
    /// <c>corpus-plan</c>: prints what the corpus WOULD be. Pure - no Outlook, no store, no
    /// writes. Run this first: it is the sheet a measurement is read against, and it costs
    /// nothing to get wrong here rather than after four hours of building.
    /// </summary>
    public static int RunPlan(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        var plan = new CorpusPlan(options.ToPlanOptions());
        int count = EffectiveCount(options, plan);
        CorpusPlanReport report = plan.Report(1, count);
        WriteReport(plan, report, output);
        return 0;
    }

    /// <summary>
    /// How many ordinals a command works over. A measurement corpus takes <c>--count</c>, which is
    /// required. A population FIXES its own count - which ordinal is threaded and which carries which
    /// attachment is part of its structure - so <c>--count</c> may be left out, and a different
    /// number is refused rather than quietly building part of one or asking for items it does not have.
    /// </summary>
    public static int EffectiveCount(CorpusOptions options, CorpusPlan plan)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(plan);
        int? fixedCount = plan.FixedItemCount;
        if (fixedCount != null)
        {
            if (options.Count != 0 && options.Count != fixedCount.Value)
            {
                throw new ArgumentException(
                    $"The {plan.Population!.Kind.ToString().ToLowerInvariant()} population holds exactly "
                    + $"{fixedCount.Value.ToString(CultureInfo.InvariantCulture)} items; --count "
                    + $"{options.Count.ToString(CultureInfo.InvariantCulture)} describes a different one. Leave --count out, "
                    + $"or give {fixedCount.Value.ToString(CultureInfo.InvariantCulture)}.");
            }

            return fixedCount.Value;
        }

        if (options.Count < 1)
        {
            throw new ArgumentException("--count <n> is required.");
        }

        return options.Count;
    }

    /// <summary>
    /// Renders a plan report. Shared by <c>corpus-plan</c> and the build's preamble.
    /// <para>
    /// Numbers are formatted under the INVARIANT culture, not the machine's. This output is
    /// meant to be saved beside the measurement results and compared across machines, and a
    /// Dutch-locale VM would otherwise write 426.407.429 where an English one writes
    /// 426,407,429 - the same figure, but not the same string, and a reader comparing two
    /// runs should not have to work out which convention each was written under.
    /// </para>
    /// </summary>
    public static void WriteReport(CorpusPlan plan, CorpusPlanReport report, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(output);
        CultureInfo invariant = CultureInfo.InvariantCulture;
        output.WriteLine($"== corpus plan '{plan.Options.CorpusId}' seed {plan.Options.Seed} "
            + $"anchor {CorpusManifest.FormatUtc(plan.Options.AnchorUtc)} ==");
        output.WriteLine("  items                 : " + report.ItemCount.ToString("N0", invariant));
        output.WriteLine("  body bytes (total)    : " + report.TotalBodyBytes.ToString("N0", invariant)
            + "  (mean " + report.MeanBodyBytes.ToString("N0", invariant) + ")");
        output.WriteLine("  bodies >= 24 KB       : " + report.BodiesAtLeast24Kb.ToString("N0", invariant));
        output.WriteLine("  bodies >= 96 KB       : " + report.BodiesAtLeast96Kb.ToString("N0", invariant));
        output.WriteLine("  bodies over sweep cap : " + report.BodiesOverSweepBodyCap.ToString("N0", invariant)
            + "  (cap " + OutlookAI.Core.Com.OutlookComSession.SweepBodyCharsCap.ToString("N0", invariant) + " chars)");
        output.WriteLine("  received range        : " + CorpusManifest.FormatUtc(report.OldestReceivedUtc)
            + " .. " + CorpusManifest.FormatUtc(report.NewestReceivedUtc));
        output.WriteLine("  per folder            : "
            + string.Join(", ", report.ByFolderId.Select(kv => plan.FolderLabel(kv.Key) + "=" + kv.Value.ToString("N0", invariant))));
        output.WriteLine("  per size class        : "
            + string.Join(", ", report.BySizeClass.Select(kv => kv.Key + "=" + kv.Value.ToString("N0", invariant))));
        output.WriteLine("  per date band         : "
            + string.Join(", ", report.ByDateBand.Select(kv => kv.Key + "=" + kv.Value.ToString("N0", invariant))));
        output.WriteLine("  unread                : " + report.UnreadItems.ToString("N0", invariant));
        output.WriteLine("  selected by window    : "
            + string.Join(", ", report.WithinDays.Select(kv => kv.Key + "d=" + kv.Value.ToString("N0", invariant))));
        if (report.UndatedItems > 0)
        {
            // Printed only when there are any, so the measurement corpus's sheet - which every
            // published measurement is read against - does not change by a single line.
            output.WriteLine("  undated               : " + report.UndatedItems.ToString("N0", invariant)
                + "  (no received date - in the folder counts, in none of the date lines above)");
        }

        WritePopulationReport(plan, report, output);
    }

    /// <summary>
    /// What a population carries beyond the corpus basics, for the plan sheet: who owns it, its
    /// conversations and attachments, and - for the hub - the probe coordinates the live-test
    /// settings must name. Printed so the values an operator copies into a settings file come off
    /// the plan rather than out of somebody's memory.
    /// </summary>
    public static void WritePopulationReport(CorpusPlan plan, CorpusPlanReport report, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(output);
        CorpusPopulation? population = plan.Population;
        if (population == null)
        {
            return;
        }

        CultureInfo invariant = CultureInfo.InvariantCulture;
        var kinds = new SortedDictionary<string, int>(StringComparer.Ordinal);
        var threads = new HashSet<int>();
        int attachments = 0;
        int probeTermBodies = 0;
        int probeTermAttachments = 0;
        var undatedKinds = new SortedDictionary<string, int>(StringComparer.Ordinal);
        for (int ordinal = report.FromOrdinal; ordinal <= report.ToOrdinal; ordinal++)
        {
            CorpusItemEnrichment? enrichment = plan.Enrich(ordinal);
            if (enrichment == null)
            {
                string undatedKind = plan.Describe(ordinal).Kind.ToString().ToLowerInvariant();
                undatedKinds[undatedKind] = undatedKinds.TryGetValue(undatedKind, out int u) ? u + 1 : 1;
                continue;
            }

            if (enrichment.ThreadKey != null)
            {
                threads.Add(enrichment.ThreadKey.Value);
            }

            foreach (CorpusAttachment attachment in enrichment.Attachments)
            {
                attachments++;
                string kind = attachment.Kind.ToString().ToLowerInvariant();
                kinds[kind] = kinds.TryGetValue(kind, out int n) ? n + 1 : 1;
                if (attachment.Text?.Contains(CorpusPopulation.ProbeTerm, StringComparison.Ordinal) == true)
                {
                    probeTermAttachments++;
                }
            }

            if (plan.BuildBody(plan.Describe(ordinal)).Contains(CorpusPopulation.ProbeTerm, StringComparison.Ordinal))
            {
                probeTermBodies++;
            }
        }

        output.WriteLine("  population            : " + population.Kind.ToString().ToLowerInvariant()
            + " v" + CorpusPopulation.Version.ToString(invariant)
            + ", owner " + population.Owner.Name + " <" + population.Owner.Address + ">");
        output.WriteLine("  conversations         : " + threads.Count.ToString(invariant));
        output.WriteLine("  attachments           : " + attachments.ToString(invariant)
            + (kinds.Count == 0 ? string.Empty : " (" + string.Join(", ", kinds.Select(k => k.Key + "=" + k.Value.ToString(invariant))) + ")"));
        output.WriteLine("  subfolders            : "
            + (population.Folders.Count == 0 ? "none" : string.Join(", ", population.Folders.Select(f => f.Path))));
        output.WriteLine("  probe term            : " + CorpusPopulation.ProbeTerm + " - in " + probeTermBodies.ToString(invariant)
            + " body(ies) and " + probeTermAttachments.ToString(invariant) + " text attachment(s)");
        output.WriteLine("  undated items         : "
            + (undatedKinds.Count == 0
                ? (population.Kind != CorpusPopulationKind.Identity && !plan.Options.IncludeUndatedItems
                    ? "none - switched off since 2026-10-03 (Q98 (a)): in a PST these kinds are dated, and Outlook will not remove it"
                    : "none")
                : string.Join(", ", undatedKinds.Select(k => k.Key + "=" + k.Value.ToString(invariant)))
                    + (population.UndatedCriterion == CorpusUndatedCriterion.IndexDatesAsPlanned
                        ? " - the contacts UNDATED in the index for LiveOrderKeyCollationTests, the appointments and tasks DATED "
                            + "at planned instants older than every mail item, from "
                            + CorpusManifest.FormatUtc(Enumerable.Range(1, plan.FixedItemCount ?? 0)
                                .Select(o => population.PlannedDeliveryUtc(o)).Where(d => d != null).Max()!.Value)
                            + " back (D62 (b), the indexed guest)"
                        : population.UndatedCriterion == CorpusUndatedCriterion.IndexHoldsNoDate
                        ? " - dated in the store, UNDATED in the index (Q98 (f)), for LiveOrderKeyCollationTests on the indexed guest"
                        : " - no delivery time, for LiveOrderKeyCollationTests")));
        if (population.SubjectOnlyProbe != null)
        {
            CorpusSubjectOnlyProbe probe = population.SubjectOnlyProbe;
            output.WriteLine("  subjectOnlyProbe      : folderPath=" + probe.FolderPath + ", subjectTerm=" + probe.SubjectTerm
                + ", senderFragment=" + probe.SenderFragment + ", storeDisplayName=<this store>");
        }
    }

    /// <summary>
    /// <c>corpus-probe</c>: settles whether this store will accept back-dated mail, and
    /// prints every rung's result. Creates and deletes a handful of throwaway items and
    /// nothing else. Always safe to run before a build - and the build runs it anyway.
    /// </summary>
    public static int RunProbe(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        CorpusPlanOptions planOptions = options.ToPlanOptions();
        if (!Vet(options, output, out _))
        {
            return 1;
        }

        // Residue an older build of this tool stranded in ANOTHER store is cleared before anything
        // new is written, so a probe never reports on top of somebody else's leftovers.
        SweepOtherStores(options, planOptions.CorpusId, output, "before the probes");

        // The sweep after the probes runs even when a probe THROWS. On OAI-UNINDEXED, 2026-09-27,
        // the undated probe threw and the sweep after it never ran, so the one check that a probe
        // left nothing in another store was skipped on exactly the run that needed it.
        try
        {
            // Placement FIRST, and the date probe inherits it. Probing dates against an item
            // that was filed somewhere other than the folder being queried cannot distinguish
            // "the date does not drive selection" from "the item is not in this folder", and the
            // first version of this tool reported the second as if it were the first.
            CorpusPlacementSurvey survey = ComCorpusMailbox.ProbePlacement(options.Store!, planOptions.CorpusId);
            CorpusPlacementMethod placement = ReportPlacementProbes(survey, output);
            (bool placementOk, string placementMessage) = CorpusPlacement.Decide(
                placement, options.AllowDraftsPlacement, Math.Max(options.Count, 1), survey.Probes, survey.TargetIsDefaultStore);
            output.WriteLine(placementMessage);

            DateTime probeInstant = planOptions.AnchorUtc.AddDays(-30);
            IReadOnlyList<CorpusDateProbe> probes =
                ComCorpusMailbox.ProbeDateFidelity(options.Store!, planOptions.CorpusId, probeInstant, placement);
            CorpusDateWriteMethod chosen = ReportProbes(probes, output);
            (bool dateOk, string message) =
                CorpusDateFidelity.Decide(chosen, options.AllowUndated, Math.Max(options.Count, 1));
            output.WriteLine(message);

            // A population's own writes, on one more throwaway item, placed with the rung that verified.
            bool enrichmentOk = true;
            bool undatedOk = true;
            if (planOptions.Population != null)
            {
                (enrichmentOk, string enrichmentMessage) = ProbeEnrichment(options, planOptions, placement, output);
                output.WriteLine(enrichmentMessage);
                (undatedOk, string undatedMessage) = ProbeUndated(options, new CorpusPlan(planOptions), output);
                output.WriteLine(undatedMessage);
            }

            return placementOk && dateOk && enrichmentOk && undatedOk ? 0 : 1;
        }
        finally
        {
            SweepOtherStores(options, planOptions.CorpusId, output, "after the probes");
        }
    }

    /// <summary>
    /// Runs the undated probe for every undated kind the population carries, and reports it. Shared
    /// by <c>corpus-probe</c> and <c>corpus-build</c>. A population with no undated item probes nothing.
    /// </summary>
    private static (bool Proceed, string Message) ProbeUndated(CorpusOptions options, CorpusPlan plan, TextWriter output)
    {
        IReadOnlyList<CorpusItemKind> kinds = plan.Population?.UndatedKinds ?? Array.Empty<CorpusItemKind>();
        CorpusUndatedCriterion criterion = plan.Population?.UndatedCriterion ?? CorpusUndatedCriterion.None;
        if (kinds.Count == 0)
        {
            return CorpusUndatedFidelity.Decide(kinds, Array.Empty<CorpusUndatedProbe>(), criterion);
        }

        output.WriteLine("== undated probe ==");
        DateTime? plannedDelivery = criterion == CorpusUndatedCriterion.IndexDatesAsPlanned
            ? DateTime.SpecifyKind(plan.Options.AnchorUtc, DateTimeKind.Utc).AddSeconds(-(plan.Population!.OldestDatedAgeSeconds + 86_400L))
            : null;
        Action<CorpusItemKind, string>? whileHeld = null;
        TimeSpan holdBudget = TimeSpan.Zero;
        if (options.UndatedIndexWaitSeconds > 0)
        {
            output.WriteLine("  each item is held for up to " + options.UndatedIndexWaitSeconds.ToString(CultureInfo.InvariantCulture)
                + " s for the index to take it in, and the index's columns are printed before it is deleted (--undated-index-wait)"
                + (plannedDelivery == null ? string.Empty : "; an appointment or a task until the index dates it as written"));
            whileHeld = CorpusUndatedIndex.CreateReader(
                output,
                TimeSpan.FromSeconds(options.UndatedIndexWaitSeconds),
                written: kind => kind is CorpusItemKind.Appointment or CorpusItemKind.Task ? plannedDelivery : null);
            holdBudget = TimeSpan.FromSeconds((double)options.UndatedIndexWaitSeconds * kinds.Count);
        }

        // Undated in the INDEX (the indexed guest's contacts, Q98 (f)): the probe writes its item exactly
        // as the build will - without trying to remove the delivery time a PST will not give up.
        if (criterion == CorpusUndatedCriterion.IndexHoldsNoDate)
        {
            output.WriteLine("  undated in the INDEX, not the store (Q98 (f)): no delivery-time removal is attempted, and the store's "
                + "date is reported, not judged - corpus-indexed checks the index");
        }

        // All three kinds the indexed guest's way (D62 (b)): the appointment and the task are given a delivery
        // time the way the build gives each one its planned instant - the youngest instant the plan uses - and
        // must read it back; the contact is written as under IndexHoldsNoDate.
        if (plannedDelivery != null)
        {
            output.WriteLine("  held to the INDEX kind by kind (D62 (b)): the appointment and the task are DATED "
                + CorpusManifest.FormatUtc(plannedDelivery.Value) + " after their first save and read back; the contact keeps the "
                + "store's delivery time, unjudged - corpus-indexed checks both in the index");
        }

        IReadOnlyList<CorpusUndatedProbe> probes = ComCorpusMailbox.ProbeUndated(
            options.Store!, plan.Options.CorpusId, kinds, whileHeld, holdBudget,
            removeDeliveryTime: CorpusUndatedCriteria.StoreMustHoldNoDate(criterion),
            plannedDeliveryUtc: plannedDelivery);
        foreach (CorpusUndatedProbe p in probes)
        {
            output.WriteLine(CorpusUndatedFidelity.Line(p));
        }

        return CorpusUndatedFidelity.Decide(kinds, probes, criterion);
    }

    /// <summary>Runs the enrichment probe and reports it. Shared by <c>corpus-probe</c> and <c>corpus-build</c>.</summary>
    private static (bool Proceed, string Message) ProbeEnrichment(
        CorpusOptions options, CorpusPlanOptions planOptions, CorpusPlacementMethod placement, TextWriter output)
    {
        output.WriteLine("== enrichment probe ==");
        CorpusEnrichmentProbe probe = ComCorpusMailbox.ProbeEnrichment(options.Store!, planOptions.CorpusId, placement);
        output.WriteLine($"  sender={probe.SenderWritten} recipients={probe.RecipientsWritten} attachment={probe.AttachmentWritten}"
            + $" conversationIndex={probe.ConversationIndexWritten}"
            + $" conversationId={(string.IsNullOrWhiteSpace(probe.ConversationId) ? "(none)" : "(computed)")}"
            + (probe.Error == null ? string.Empty : $" error={probe.Error}"));
        return CorpusEnrichmentFidelity.Decide(probe);
    }

    /// <summary>
    /// Every probe <c>corpus-build</c> runs before it writes a single corpus item - placement, dates,
    /// and for a population its enrichment and undated kinds - each printed, and the first refusal
    /// ending it. False means REFUSE: nothing is to be built.
    /// </summary>
    private static bool RunBuildProbes(
        CorpusOptions options,
        CorpusPlanOptions planOptions,
        CorpusPlan plan,
        int count,
        TextWriter output,
        out CorpusPlacementMethod placement,
        out IReadOnlyList<CorpusDateProbe> probes,
        out CorpusDateWriteMethod chosen)
    {
        probes = Array.Empty<CorpusDateProbe>();
        chosen = CorpusDateWriteMethod.None;
        CorpusPlacementSurvey survey = ComCorpusMailbox.ProbePlacement(options.Store!, planOptions.CorpusId);
        placement = ReportPlacementProbes(survey, output);
        (bool placementOk, string placementMessage) = CorpusPlacement.Decide(
            placement, options.AllowDraftsPlacement, count, survey.Probes, survey.TargetIsDefaultStore);
        output.WriteLine(placementMessage);
        if (!placementOk)
        {
            return false;
        }

        DateTime probeInstant = planOptions.AnchorUtc.AddDays(-30);
        probes = ComCorpusMailbox.ProbeDateFidelity(options.Store!, planOptions.CorpusId, probeInstant, placement);
        chosen = ReportProbes(probes, output);
        (bool proceed, string message) = CorpusDateFidelity.Decide(chosen, options.AllowUndated, count);
        output.WriteLine(message);
        if (!proceed)
        {
            return false;
        }

        // A population is built only where one throwaway item proved every one of its own writes
        // lands - sender, the owner as a RESOLVED recipient, attachment and conversation index. No
        // override, like the store guard: a population missing any of them is one its tests would misread.
        if (planOptions.Population != null)
        {
            (bool enrichmentOk, string enrichmentMessage) = ProbeEnrichment(options, planOptions, placement, output);
            output.WriteLine(enrichmentMessage);
            if (!enrichmentOk)
            {
                return false;
            }

            // And every UNDATED kind the population carries, one throwaway item each: that it lands
            // in its own folder of the TARGET store, keeps its tag, and carries no delivery time.
            (bool undatedOk, string undatedMessage) = ProbeUndated(options, plan, output);
            output.WriteLine(undatedMessage);
            if (!undatedOk)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// <c>corpus-build</c>: creates the corpus. Vets the store, probes the dates, prints the
    /// plan, and only then - and only with <c>--execute</c> - writes anything. Resumable:
    /// it builds the ordinals the manifest does not already record, so re-running it after
    /// an interruption continues, and re-running it after completion does nothing.
    /// </summary>
    public static int RunBuild(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        if (string.IsNullOrWhiteSpace(options.ManifestPath))
        {
            throw new ArgumentException("--manifest <path> is required - without it nothing could ever be torn down.");
        }

        CorpusPlanOptions planOptions = options.ToPlanOptions();
        var plan = new CorpusPlan(planOptions);
        int count = EffectiveCount(options, plan);
        if (!Vet(options, output, out CorpusStoreFacts facts))
        {
            return 1;
        }

        WriteReport(plan, plan.Report(1, count), output);

        CorpusManifest? existing = LoadManifest(options.ManifestPath!, output);
        if (existing != null)
        {
            CorpusManifestMismatch mismatch = existing.CheckCompatible(planOptions, options.Store!);
            if (mismatch != CorpusManifestMismatch.None)
            {
                output.WriteLine($"REFUSING to continue: {CorpusManifest.Explain(mismatch)}.");
                return 1;
            }

            output.WriteLine($"Existing manifest: {existing.Items.Count:N0} items, {existing.Folders.Count} created folders"
                + $"{(existing.UnparseableLines.Count > 0 ? $", {existing.UnparseableLines.Count} unreadable line(s)" : string.Empty)}.");
        }

        if (!options.Execute)
        {
            int todo = existing == null ? count : existing.MissingOrdinals(count).Count();
            output.WriteLine($"Dry-run complete; {todo:N0} item(s) would be created. Nothing written, and "
                + "no probe was run (every probe creates items). Re-run with --execute.");
            return 0;
        }

        // Every probe below writes throwaway items, and on OAI-UNINDEXED (2026-09-24) twelve of an
        // older build's were stranded in another store's Drafts. Every store but the target is
        // swept of this corpus's probe items before the probes and again once they are done -
        // whether they passed or not - so a refused build leaves nothing behind either.
        CorpusPlacementMethod placement;
        IReadOnlyList<CorpusDateProbe> probes;
        CorpusDateWriteMethod chosen;
        SweepOtherStores(options, planOptions.CorpusId, output, "before the probes");
        try
        {
            if (!RunBuildProbes(options, planOptions, plan, count, output,
                    out CorpusPlacementMethod probedPlacement, out IReadOnlyList<CorpusDateProbe> probedDates,
                    out CorpusDateWriteMethod probedChosen))
            {
                return 1;
            }

            placement = probedPlacement;
            probes = probedDates;
            chosen = probedChosen;
        }
        finally
        {
            SweepOtherStores(options, planOptions.CorpusId, output, "after the probes");
        }

        TimeSpan writeShift = ShiftFrom(probes, chosen);
        if (writeShift != TimeSpan.Zero)
        {
            output.WriteLine($"Applying a write shift of {writeShift} so the stored date lands on the requested one "
                + "(the PropertyAccessor converted this store's write from local time).");
        }

        CorpusManifest manifest = existing ?? CorpusManifest.Create(
            ManifestHeader(planOptions, options, facts, chosen.ToString(), placement.ToString()));

        // SCOPED, not a using declaration. The census below reads this manifest back, and it
        // must read a file nobody is holding open for write - see CorpusManifest.ReadFile for
        // what a method-scoped writer cost. ReadFile now tolerates a live writer as well; both
        // halves are kept, because the census should in any case be reading a finished file.
        ComCorpusMailbox.BuildOutcome outcome;
        using (StreamWriter writer = OpenManifest(options.ManifestPath!, existing == null, manifest.Header))
        {
            outcome = ComCorpusMailbox.Build(
                plan,
                options.Store!,
                count,
                chosen,
                placement,
                writeShift,
                manifest,
                item =>
                {
                    // Flushed per item on purpose. A build runs for hours and will be
                    // interrupted; the cost of a flush is nothing beside a COM item write, and
                    // an unflushed line is an item nothing can ever delete.
                    writer.WriteLine(CorpusManifest.RenderLine(item));
                    writer.Flush();
                },
                folder =>
                {
                    writer.WriteLine(CorpusManifest.RenderLine(folder));
                    writer.Flush();
                },
                p => output.WriteLine(
                    $"  progress: created {p.Created:N0}, skipped {p.Skipped:N0}, failed {p.Failed:N0}, "
                    + $"remaining {p.Remaining:N0}, {p.BodyBytesWritten:N0} body bytes, {p.Elapsed:hh\\:mm\\:ss} elapsed"),
                options.ProgressEvery);
        }

        output.WriteLine($"Build finished: created {outcome.Created:N0}, already present {outcome.Skipped:N0}, "
            + $"failed {outcome.Failed:N0}, {outcome.BodyBytesWritten:N0} body bytes in {outcome.Elapsed:hh\\:mm\\:ss}"
            + $" ({Rate(outcome.Created, outcome.Elapsed)}).");
        if (outcome.FirstError != null)
        {
            output.WriteLine($"  first failure: {outcome.FirstError}");
        }

        // A build that reports success is not a build that produced a corpus. The first real
        // one created 40 000 items with zero failures and put every one of them in Drafts,
        // plus 5 532 copies in the Outbox, and said nothing. The census is a read-only scan
        // of what is now in the store, compared against the plan, and it decides the exit
        // code alongside the failure count.
        bool clean = RunCensusPass(options, plan, count, output);
        return outcome.Failed == 0 && clean ? 0 : 1;
    }

    /// <summary>
    /// <c>corpus-census</c>: READ-ONLY. Scans the store and says whether the corpus that is
    /// there is the corpus the plan describes - right count, right folders, one copy each,
    /// and nothing stranded in Drafts or the Outbox. Safe at any time; it is what a build
    /// runs on itself. For a population it also reads every item back and checks the sender,
    /// recipients, attachments and conversation the plan gave it.
    /// </summary>
    public static int RunCensus(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        var plan = new CorpusPlan(options.ToPlanOptions());
        if (plan.FixedItemCount == null && options.Count < 1)
        {
            throw new ArgumentException("--count <n> is required - a census compares against a plan of a known size.");
        }

        int count = EffectiveCount(options, plan);
        if (!Vet(options, output, out _))
        {
            return 1;
        }

        return RunCensusPass(options, plan, count, output) ? 0 : 1;
    }

    /// <summary>
    /// <c>corpus-folders</c>: READ-ONLY. Lists a store's default folders, each found without the lookup
    /// that creates one, and its visible folder tree with item counts - behind the same store and
    /// profile guard as every other verb, so it cannot be pointed at a store the operator did not
    /// name on <c>--allow-store</c>, or run in a profile that holds an account. Needs no corpus id,
    /// seed or anchor: it describes the store, not a corpus.
    /// </summary>
    public static int RunFolders(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        if (!Vet(options, output, out _))
        {
            return 1;
        }

        foreach (string line in CorpusFolderListing.Render(options.Store!, ComCorpusMailbox.ListFolders(options.Store!)))
        {
            output.WriteLine(line);
        }

        return 0;
    }

    /// <summary>The census itself, shared by <c>corpus-census</c> and the build's own check.</summary>
    private static bool RunCensusPass(CorpusOptions options, CorpusPlan plan, int count, TextWriter output)
    {
        CorpusManifest? manifest = LoadManifest(options.ManifestPath, output);
        ComCorpusMailbox.ScanResult scan =
            ComCorpusMailbox.Scan(options.Store!, plan.Options.CorpusId, manifest, plan.Population);
        CorpusCensusReport census = CorpusCensus.Compare(
            plan,
            count,
            scan.Items.Select(r => new CorpusSighting(r.Ordinal, r.FolderId)),
            scan.LegacyTagged);
        (bool clean, string message) = CorpusCensus.Decide(census);
        output.WriteLine(message);
        if (plan.Population == null)
        {
            return clean;
        }

        // The census proves the items are there, once each, where the plan files them. A
        // population also has to CARRY what its tests read, and a write Outlook declined leaves an
        // item the census cannot tell from a good one - so every item is read back. It needs the
        // manifest's EntryIDs; without one there is nothing to read back by, and that is a fault.
        if (manifest == null)
        {
            output.WriteLine("Population read-back: SKIPPED - no manifest, so no EntryID to read any item back by. "
                + "A population census without its manifest proves only the counts.");
            return false;
        }

        IReadOnlyList<CorpusEnrichmentObservation> observations = ComCorpusMailbox.ReadEnrichment(options.Store!, manifest, plan);
        (bool enriched, string enrichmentMessage) =
            CorpusEnrichmentCheck.Decide(CorpusEnrichmentCheck.Compare(plan, count, observations));
        output.WriteLine(enrichmentMessage);
        WriteSubjectOnlyProbeLine(plan, options, output);
        return clean && enriched;
    }

    /// <summary>
    /// The four values a test guest's <c>subjectOnlyProbe</c> settings block must carry, printed by
    /// the build and the census of a hub population so they are copied, not remembered.
    /// </summary>
    private static void WriteSubjectOnlyProbeLine(CorpusPlan plan, CorpusOptions options, TextWriter output)
    {
        CorpusSubjectOnlyProbe? probe = plan.Population?.SubjectOnlyProbe;
        if (probe == null)
        {
            return;
        }

        output.WriteLine("For the live-test settings: probeTerm=" + CorpusPopulation.ProbeTerm
            + "; subjectOnlyProbe = { storeDisplayName: " + options.Store + ", folderPath: " + probe.FolderPath
            + ", subjectTerm: " + probe.SubjectTerm + ", senderFragment: " + probe.SenderFragment + " }.");
    }

    /// <summary>
    /// <c>corpus-verify</c>: PURE. Reads the manifest, works out what shift the store already
    /// carries, and says whether the corpus can still answer the questions it exists for.
    /// No Outlook, no store, nothing written - so it can run anywhere, including as the first
    /// thing a test run does.
    /// <para>
    /// This is the check that converts a silent lie into a loud failure. A corpus anchored on
    /// a fixed date stops filling the narrow measurement windows a few weeks later, and every
    /// test asking about those windows keeps PASSING, because selecting nothing is a valid
    /// answer about an empty window.
    /// </para>
    /// </summary>
    public static int RunVerify(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        var plan = new CorpusPlan(options.ToPlanOptions());
        int count = EffectiveCount(options, plan);

        if (string.IsNullOrWhiteSpace(options.ManifestPath))
        {
            throw new ArgumentException(
                "--manifest <path> is required. The shift the store already carries is derived from what the "
                + "manifest records each item as holding; without it there is nothing to compare the plan against.");
        }

        CorpusManifest manifest = LoadManifest(options.ManifestPath!, output)
            ?? throw new ArgumentException($"Manifest not found: {options.ManifestPath}");

        (TimeSpan applied, bool provable) =
            CorpusReanchor.DeriveAppliedShift(plan, manifest, out int agreeing, out int dated);
        output.WriteLine($"Manifest records {manifest.Items.Count:N0} item(s), {dated:N0} of them dated; "
            + $"{agreeing:N0} agree on the shift now applied.");

        CorpusFreshnessReport report = CorpusFreshness.Evaluate(
            plan,
            count,
            applied,
            DateTime.UtcNow,
            options.Windows.Count > 0 ? options.Windows : null,
            provable);
        (bool proceed, string message) = CorpusFreshness.Decide(report);
        output.WriteLine(message);
        return proceed ? 0 : 1;
    }

    /// <summary>
    /// The notice <c>corpus-reanchor</c> prints instead of running. Retired on the
    /// maintainer's decision, 2026-08-25: <b>rebuilding is the supported way to deal with a
    /// stale corpus</b>, and a re-anchor is not to be used until its write path is diagnosed.
    /// <para>
    /// The evidence: a run over 20 000 items reported "rewritten 20,000, refused 0, failed 0"
    /// and left every item dated inside the six minutes the tool had been running - the whole
    /// age-band structure replaced, and the manifest overwritten with the read-back values as
    /// though they had been the intention. The per-item <see cref="CorpusReanchor.WriteLanded"/>
    /// check added afterwards now refuses on the FIRST item instead, because the date-write
    /// method is chosen by a probe that creates THROWAWAY items and is then reused, unverified,
    /// on already-delivered ones. That refusal is why the command is kept rather than deleted.
    /// </para>
    /// <para>
    /// A rebuild is deterministic and the recorded one was 20 000 items in 13m25s, which is
    /// less time than diagnosing a write path that has already destroyed a corpus once.
    /// </para>
    /// </summary>
    public static string ReanchorRetiredNotice =>
        "REFUSING: corpus-reanchor is RETIRED (2026-08-25). Rebuilding is the supported way to deal with a stale "
        + "corpus - it is deterministic, and the recorded build was 20,000 items in 13m25s. Do not re-anchor until "
        + "the write path is diagnosed: the date-write method is chosen by a probe that CREATES THROWAWAY ITEMS "
        + "and is then reused, unverified, on already-delivered ones, and a run over 20,000 items once reported "
        + "'rewritten 20,000, refused 0, failed 0' while dating every item inside the six minutes the tool had "
        + "been running. The command is kept, not deleted, because its per-item write-landed guard is what stops "
        + "that repeating. To rebuild: corpus-teardown --execute (or delete the .pst), then corpus-build. To "
        + "diagnose the write path, and for nothing else, pass --diagnose-write-path.";

    /// <summary>
    /// <c>corpus-reanchor</c>: RETIRED. It moved every item's received and submit instants
    /// forward so the corpus's newest edge landed where <c>--to</c> said, without regenerating
    /// anything. It now prints <see cref="ReanchorRetiredNotice"/> and refuses unless
    /// <c>--diagnose-write-path</c> is given; see that notice for why.
    /// </summary>
    public static int RunReanchor(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);

        // FIRST, before every argument check and long before COM: the notice is the whole
        // point of keeping the command, and an operator who mistyped an argument must still
        // be told that re-anchoring is not the maintenance path.
        if (!options.DiagnoseWritePath)
        {
            output.WriteLine(ReanchorRetiredNotice);
            return 1;
        }

        output.WriteLine("--diagnose-write-path given: proceeding for DIAGNOSIS ONLY. This is not a maintenance "
            + "path. Rebuilding is. " + ReanchorRetiredNotice);
        if (options.Count < 1)
        {
            throw new ArgumentException("--count <n> is required.");
        }

        if (string.IsNullOrWhiteSpace(options.ManifestPath))
        {
            throw new ArgumentException(
                "--manifest <path> is required. A re-anchor addresses items by the EntryIDs the manifest records, "
                + "and there is no other way for it to know what it is allowed to write to.");
        }

        if (options.ToUtc == null)
        {
            throw new ArgumentException("--to <now|yyyy-MM-dd|yyyy-MM-ddTHH:mm:ssZ> is required.");
        }

        CorpusPlanOptions planOptions = options.ToPlanOptions();
        var plan = new CorpusPlan(planOptions);
        if (!Vet(options, output, out _))
        {
            return 1;
        }

        CorpusManifest manifest = LoadManifest(options.ManifestPath!, output)
            ?? throw new ArgumentException($"Manifest not found: {options.ManifestPath}");
        CorpusManifestMismatch mismatch = manifest.CheckCompatible(planOptions, options.Store!);
        if (mismatch != CorpusManifestMismatch.None)
        {
            output.WriteLine($"REFUSING to re-anchor: {CorpusManifest.Explain(mismatch)}.");
            return 1;
        }

        (TimeSpan applied, bool provable) =
            CorpusReanchor.DeriveAppliedShift(plan, manifest, out int agreeing, out int dated);
        output.WriteLine($"Manifest records {manifest.Items.Count:N0} item(s), {dated:N0} dated, "
            + $"{agreeing:N0} agreeing on the shift now applied.");
        if (!provable)
        {
            output.WriteLine("REFUSING: the manifest cannot say what shift the store already carries, so this run "
                + "could not tell an item it has already moved from one it has not. Rebuild the manifest with "
                + "corpus-reindex first.");
            return 1;
        }

        CorpusReanchorPlan work = CorpusReanchor.Build(plan, manifest, options.Count, options.ToUtc.Value);
        (bool proceed, string message) = CorpusReanchor.Decide(work, applied, options.AllowBackwards);
        output.WriteLine(message);
        if (!proceed)
        {
            return 1;
        }

        if (!options.Execute)
        {
            output.WriteLine("Dry-run complete; nothing written, and the date probe was not run (it creates items). "
                + "Re-run with --execute.");
            return 0;
        }

        // The same two probes the build runs, and for the same reason: a re-anchor writes the
        // same two date properties through the same PropertyAccessor, so it needs the rung
        // this store verified AND the local-time compensation that rung required. Skipping
        // them would move the whole corpus by the machine's UTC offset. Both write throwaway
        // items, so every other store is swept of this corpus's probe items around them.
        SweepOtherStores(options, planOptions.CorpusId, output, "before the probes");
        IReadOnlyList<CorpusDateProbe> probes;
        try
        {
            CorpusPlacementSurvey survey = ComCorpusMailbox.ProbePlacement(options.Store!, planOptions.CorpusId);
            CorpusPlacementMethod placement = ReportPlacementProbes(survey, output);
            DateTime probeInstant = work.TargetAnchorUtc.AddDays(-30);
            probes = ComCorpusMailbox.ProbeDateFidelity(options.Store!, planOptions.CorpusId, probeInstant, placement);
        }
        finally
        {
            SweepOtherStores(options, planOptions.CorpusId, output, "after the probes");
        }

        CorpusDateWriteMethod chosen = ReportProbes(probes, output);
        (bool dateOk, string dateMessage) = CorpusDateFidelity.Decide(chosen, options.AllowUndated, options.Count);
        output.WriteLine(dateMessage);
        if (!dateOk)
        {
            return 1;
        }

        TimeSpan writeShift = ShiftFrom(probes, chosen);
        if (writeShift != TimeSpan.Zero)
        {
            output.WriteLine($"Applying a write shift of {writeShift} so the stored date lands on the requested one.");
        }

        using StreamWriter writer = OpenManifest(options.ManifestPath!, writeHeader: false, manifest.Header);
        ComCorpusMailbox.ReanchorOutcome outcome = ComCorpusMailbox.Reanchor(
            work,
            options.Store!,
            planOptions.CorpusId,
            chosen,
            writeShift,
            CorpusSafety.BuildEntryIdAllowlist(manifest.EntryIds),
            item =>
            {
                // Flushed per item, exactly as the build does: the run is long, it will be
                // interrupted, and an unflushed line is an item the next run would rewrite
                // for no reason.
                writer.WriteLine(CorpusManifest.RenderLine(item));
                writer.Flush();
            },
            p => output.WriteLine(
                $"  progress: rewritten {p.Created:N0}, remaining {p.Remaining:N0}, failed {p.Failed:N0}, "
                + $"{p.Elapsed:hh\\:mm\\:ss} elapsed"),
            options.ProgressEvery);

        output.WriteLine($"Re-anchor finished: rewritten {outcome.Rewritten:N0}, already correct "
            + $"{outcome.AlreadyCorrect:N0}, refused by rule {outcome.Refused:N0}, already gone {outcome.Gone:N0}, "
            + $"failed {outcome.Failed:N0}, in {outcome.Elapsed:hh\\:mm\\:ss}.");
        if (outcome.FirstError != null)
        {
            output.WriteLine($"  first failure: {outcome.FirstError}");
        }

        return outcome.Failed == 0 && outcome.Refused == 0 && outcome.Gone == 0 ? 0 : 1;
    }

    /// <summary>
    /// <c>corpus-teardown</c>: removes exactly what the manifest records, then whatever
    /// those deletions turned into. Refuses without a manifest - deleting by subject alone
    /// is the thing the mailbox-safety rules forbid, and there is no flag for it.
    /// </summary>
    public static int RunTeardown(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        if (string.IsNullOrWhiteSpace(options.ManifestPath))
        {
            throw new ArgumentException(
                "--manifest <path> is required. Teardown deletes by EntryID allowlist AND subject tag, both; "
                + "without the manifest there is no allowlist and the command has nothing it is allowed to do. "
                + "Use corpus-reindex to rebuild a candidate manifest by reading the store.");
        }

        if (!Vet(options, output, out _))
        {
            return 1;
        }

        CorpusManifest manifest = LoadManifest(options.ManifestPath!, output)
            ?? throw new ArgumentException($"Manifest not found: {options.ManifestPath}");
        CorpusPlanOptions planOptions = options.ToPlanOptions();
        CorpusManifestMismatch mismatch = manifest.CheckCompatible(planOptions, options.Store!);
        if (mismatch != CorpusManifestMismatch.None)
        {
            output.WriteLine($"REFUSING to tear down: {CorpusManifest.Explain(mismatch)}.");
            return 1;
        }

        output.WriteLine($"Manifest records {manifest.Items.Count:N0} item(s) and {manifest.Folders.Count} created folder(s).");

        // A population's undated items live in the Calendar, Contacts and Tasks; the scans below
        // walk those folders only when they know the population is there.
        CorpusPopulation? population = planOptions.Population == null ? null : new CorpusPlan(planOptions).Population;
        if (!options.Execute)
        {
            ComCorpusMailbox.ScanResult present =
                ComCorpusMailbox.Scan(options.Store!, planOptions.CorpusId, manifest, population);
            output.WriteLine($"Dry-run: a read-only scan finds {present.Items.Count:N0} corpus item(s) in the store. "
                + "Nothing deleted. Re-run with --execute.");
            if (present.LegacyTagged > 0)
            {
                output.WriteLine(LegacyCorpusRefusal(present.LegacyTagged));
                return 1;
            }

            return 0;
        }

        ComCorpusMailbox.TeardownOutcome outcome =
            ComCorpusMailbox.Teardown(options.Store!, planOptions.CorpusId, manifest, population);
        if (outcome.LegacyTagged > 0)
        {
            // Reported instead of the counts, not beside them: nothing was attempted, so a
            // "considered 0, deleted 0" line would read as a corpus that was already gone.
            output.WriteLine(LegacyCorpusRefusal(outcome.LegacyTagged));
            return 1;
        }

        output.WriteLine(TeardownLine(outcome));
        output.WriteLine($"Post-teardown scan finds {outcome.RemainingInStore:N0} corpus item(s) remaining (expected 0).");

        // And every OTHER store this corpus's probes could have written into. A probe item is never
        // in the manifest - it is not a corpus item - so the teardown above cannot reach one that a
        // probe stranded outside the target, and on OAI-UNINDEXED (2026-09-24) twelve were.
        SweepOtherStores(options, planOptions.CorpusId, output, "teardown");
        return outcome.RemainingInStore == 0 && outcome.Failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// The counts a teardown ends with. The folders are said to be MOVED: in a data file, deleting a folder moves it to
    /// Deleted Items (runbook section 3b, item 7).
    /// </summary>
    public static string TeardownLine(ComCorpusMailbox.TeardownOutcome outcome)
        // Invariant explicitly, for the reason LegacyCorpusRefusal gives.
        => string.Create(
            CultureInfo.InvariantCulture,
            $"Teardown: considered {outcome.Considered:N0}, deleted {outcome.Deleted:N0}, refused by rule {outcome.RefusedByRule:N0}, "
            + $"already gone {outcome.AlreadyGone:N0}, failed {outcome.Failed:N0}, "
            + $"folders moved to Deleted Items {outcome.FoldersMoved}.");

    /// <summary>
    /// What a command says when the store holds a corpus built before the tag split. Shared,
    /// because a refusal an operator meets in three different commands must not be three
    /// different sentences.
    /// </summary>
    public static string LegacyCorpusRefusal(int legacyTagged)
        // Invariant explicitly, not by inheriting Program.Main's thread culture: this string is
        // pinned by a test, and a test host runs under the machine's own culture - where a
        // Dutch-locale VM writes 20.000 for the same number an English one writes 20,000.
        => $"REFUSING: {legacyTagged.ToString("N0", CultureInfo.InvariantCulture)} item(s) in this store carry the OLD corpus tag "
            + $"'{CorpusPlan.LegacySubjectTag}' rather than '{CorpusPlan.SubjectTag}'. That is a corpus built "
            + "before 2026-08-25, when the corpus shared the live tier's artifact tag. This build's delete and "
            + "rewrite predicates require the current tag, so it cannot address a single one of those items - and "
            + "refusing is deliberate rather than a gap: a corpus lives in its own local .pst, so deleting that "
            + "file removes it completely, which is both cheaper and more certain than a second delete predicate "
            + "keyed on the artifact tag. Delete the .pst and build a fresh corpus.";

    /// <summary>
    /// How often <c>corpus-indexed</c> asks the index again while it waits. The indexer takes a
    /// population of a few dozen items in over minutes; asking more often only adds load.
    /// </summary>
    public static readonly TimeSpan IndexedPollInterval = TimeSpan.FromSeconds(15);

    /// <summary>
    /// <c>corpus-indexed</c>: READ-ONLY, and it never opens Outlook - it asks the Windows Search
    /// index, the way the product does, whether every item of a POPULATION has a row there, and
    /// with <c>--wait-seconds</c> keeps asking until it has or the time is up. Exit 0 only when
    /// the whole population is indexed.
    /// <para>
    /// It exists for the per-run hub rebuild (<c>Testbed/guest/Reset-HubPopulation.ps1</c>): a live
    /// run started on a hub the indexer has only half taken in measures half a hub, and every index
    /// test reads the hub. The received dates are compared with the store's and any systematic
    /// difference is printed with its size (<see cref="CorpusIndexCoverage"/>).
    /// </para>
    /// </summary>
    public static int RunIndexed(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        var plan = new CorpusPlan(options.ToPlanOptions());
        if (plan.Population == null)
        {
            throw new ArgumentException(
                "corpus-indexed measures a fixture POPULATION (--population hub|bystander|identity), whose size is fixed. "
                + "The measurement corpus has its own freshness check - corpus-verify - and draining a 160,000-item store "
                + "row by row to count it is not a check anybody should wait on.");
        }

        int count = EffectiveCount(options, plan);
        CorpusManifest? manifest = LoadManifest(options.ManifestPath, output);
        OutlookAI.Core.IndexSearch.IndexSearchService service =
            OutlookAI.Core.IndexSearch.IndexSearchService.CreateDefault(out string provider);
        output.WriteLine("Index provider: " + provider);

        // Monotonic: the wait is a duration, and a clock step on the guest must not end it early
        // or stretch it (T1/LiveTierClockDriftTests holds the live tier to the same rule).
        var waited = System.Diagnostics.Stopwatch.StartNew();
        TimeSpan budget = TimeSpan.FromSeconds(options.WaitSeconds);
        while (true)
        {
            CorpusIndexCoverageReport report = MeasureIndexCoverage(service, plan, count, options.Store!, manifest);
            (bool complete, string message) = CorpusIndexCoverage.Decide(report);
            output.WriteLine($"[{(int)waited.Elapsed.TotalSeconds,5} s] " + message);
            if (complete)
            {
                return 0;
            }

            TimeSpan left = budget - waited.Elapsed;
            if (left <= TimeSpan.Zero)
            {
                output.WriteLine(options.WaitSeconds == 0
                    ? "Asked once (no --wait-seconds). Not complete."
                    : $"Gave up after {options.WaitSeconds.ToString(CultureInfo.InvariantCulture)} s. Not complete: is Outlook "
                        + "running on the profile that mounts this store? The indexer only advances while it does.");
                return 1;
            }

            Thread.Sleep(left < IndexedPollInterval ? left : IndexedPollInterval);
        }
    }

    /// <summary>
    /// One pass of <see cref="RunIndexed"/>: finds the store's index scope - by the 2000-row sample,
    /// then by mail addressed to it, exactly as the live tier does - and reads every message row
    /// under it whose subject parses as this population's.
    /// </summary>
    private static CorpusIndexCoverageReport MeasureIndexCoverage(
        OutlookAI.Core.IndexSearch.IndexSearchService service, CorpusPlan plan, int count, string store, CorpusManifest? manifest)
    {
        OutlookAI.Core.IndexSearch.StoreScopeInfo? scope = service.DiscoverStoreScopes(2000)
                .FirstOrDefault(s => string.Equals(s.StoreDisplayName, store, StringComparison.OrdinalIgnoreCase))
            ?? (CorpusMailboxOwner.IsAddress(store) ? service.TryDiscoverStoreScopeByAddress(store) : null);
        var rows = new List<CorpusIndexedRow>();
        if (scope != null)
        {
            OutlookAI.Core.IndexSearch.IndexSearchResult result = service.Search(new OutlookAI.Core.IndexSearch.IndexQuery
            {
                Scope = scope.StorePrefix,
                Kinds = OutlookAI.Core.IndexSearch.KindFilter.MessagesOnly,
                Top = Math.Min(OutlookAI.Core.IndexSearch.WsSqlBuilder.MaxTop, (count * 4) + 200),
            });
            foreach (OutlookAI.Core.IndexSearch.IndexHit hit in result.Hits)
            {
                if (!hit.IsAttachmentHit
                    && CorpusPlan.ClassifySubject(hit.Subject, plan.Options.CorpusId, out int ordinal) == CorpusSubjectKind.Current)
                {
                    rows.Add(new CorpusIndexedRow(ordinal, hit.DateReceivedUtc));
                }
            }
        }

        return CorpusIndexCoverage.Compare(plan, count, rows, manifest);
    }

    /// <summary>
    /// <c>corpus-reindex</c>: READ-ONLY. Walks the store, finds every item whose subject
    /// parses as this corpus's, and writes a fresh manifest of what it found. The recovery
    /// path for a lost or truncated manifest - and it is deliberately a separate command
    /// producing a file a human can look at, rather than something teardown does for itself.
    /// </summary>
    public static int RunReindex(CorpusOptions options, TextWriter output)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(output);
        if (string.IsNullOrWhiteSpace(options.ManifestPath))
        {
            throw new ArgumentException("--manifest <path> is required - it is where the rebuilt manifest is written.");
        }

        CorpusPlanOptions planOptions = options.ToPlanOptions();
        if (!Vet(options, output, out CorpusStoreFacts facts))
        {
            return 1;
        }

        CorpusPopulation? population = planOptions.Population == null ? null : new CorpusPlan(planOptions).Population;
        ComCorpusMailbox.ScanResult scan = ComCorpusMailbox.Scan(options.Store!, planOptions.CorpusId, null, population);
        IReadOnlyList<ComCorpusMailbox.ScanRow> rows = scan.Items;
        output.WriteLine($"Read-only scan found {rows.Count:N0} corpus item(s) "
            + $"across {rows.Select(r => r.FolderId).Distinct().Count()} folder(s).");
        if (scan.LegacyTagged > 0)
        {
            // A reindex is read-only, so it says what it saw rather than refusing to look -
            // but it does not write a manifest for a corpus teardown will not accept.
            output.WriteLine(LegacyCorpusRefusal(scan.LegacyTagged));
            return 1;
        }

        if (!options.Execute)
        {
            output.WriteLine("Dry-run: no manifest written. Re-run with --execute.");
            return 0;
        }

        CorpusManifestHeader header = ManifestHeader(planOptions, options, facts, "reindexed", "reindexed");
        using (StreamWriter writer = OpenManifest(options.ManifestPath!, writeHeader: true, header))
        {
            // The created folders first, as a build writes them: teardown removes a folder only
            // when the manifest records its EntryID, so a recovered manifest that left them out
            // would strand every folder the build made, empty but permanent.
            foreach (CorpusManifestFolder folder in scan.Folders)
            {
                writer.WriteLine(CorpusManifest.RenderLine(folder));
            }

            foreach (ComCorpusMailbox.ScanRow row in rows.OrderBy(r => r.Ordinal))
            {
                writer.WriteLine(CorpusManifest.RenderLine(
                    new CorpusManifestItem(row.Ordinal, row.EntryId, row.FolderId, 0, null)));
            }
        }

        output.WriteLine($"Wrote {rows.Count:N0} entries and {scan.Folders.Count} created folder(s) to {options.ManifestPath}. "
            + "Inspect it before handing it to corpus-teardown - it records what is in the store now, "
            + "not what a build claimed to create.");
        return 0;
    }

    /// <summary>
    /// The gate every corpus command passes through: the caller's allowlist AND four
    /// independent COM facts must agree the target is a local .pst. Prints the verdict
    /// either way.
    /// </summary>
    /// <summary>
    /// The header a manifest opens with: the plan it was built from and the store it was built in, then
    /// how dates were written and items placed. A build and a re-index each wrote it out until the
    /// code-sharing refactor's stage S6.
    /// </summary>
    private static CorpusManifestHeader ManifestHeader(
        CorpusPlanOptions planOptions, CorpusOptions options, CorpusStoreFacts facts, string dateWriteMethod, string placementMethod) =>
        new CorpusManifestHeader(
            CorpusManifest.CurrentVersion,
            planOptions.CorpusId,
            planOptions.Seed,
            CorpusManifest.FormatUtc(planOptions.AnchorUtc),
            planOptions.ShapeKey,
            options.Store!,
            facts.FilePath,
            dateWriteMethod,
            placementMethod);

    private static bool Vet(CorpusOptions options, TextWriter output, out CorpusStoreFacts facts)
    {
        if (string.IsNullOrWhiteSpace(options.Store))
        {
            throw new ArgumentException("--store <display name> is required.");
        }

        facts = ComCorpusMailbox.ReadStoreFacts(options.Store!);
        CorpusProfileFacts profile = ComCorpusMailbox.ReadProfileFacts(options.Store!);
        CorpusStoreRefusal refusal = CorpusSafety.Evaluate(facts, profile, options.AllowStores);
        output.WriteLine(CorpusSafety.Explain(refusal, facts, profile));

        // The profile NAME leads this line, because it is the fact that decides whether the
        // rest of it is about the store the operator has in mind - see CorpusSafety.Explain.
        output.WriteLine($"  bound profile: {profile.ProfileName ?? "(unreadable)"}"
            + $", profile accounts: {(profile.AccountCount == null ? "(unreadable)" : profile.AccountCount)}"
            + $", delivering into this store: {profile.AccountsDeliveringToTarget}"
            + $", unreadable delivery store: {profile.AccountsWithUnreadableDeliveryStore}");
        if (refusal != CorpusStoreRefusal.None)
        {
            return false;
        }

        output.WriteLine($"  store file: {facts.FilePath}");
        return true;
    }

    /// <summary>
    /// Prints every placement rung's result and returns the one to build with. The
    /// "landed in" column is the useful one when a rung fails: it says where the store put
    /// the item instead, which is the difference between a diagnosis and a shrug.
    /// </summary>
    private static CorpusPlacementMethod ReportPlacementProbes(
        CorpusPlacementSurvey survey, TextWriter output)
    {
        output.WriteLine("== placement probe ==");
        output.WriteLine("  target store: " + (survey.TargetIsDefaultStore
            ? "the profile's DEFAULT store - every rung is probed"
            : "NOT the profile's default store - only the rungs whose item is never unsent ("
                + string.Join(", ", CorpusPlacement.NonDefaultStoreLadder) + ") are probed; every other rung files its "
                + "item in the default store's Drafts first"));
        output.WriteLine("  target folder: '" + survey.TargetFolderName + "'" + (survey.TargetIsStandIn
            ? " - a STAND-IN: the store has no visible Inbox of its own, and keeps none"
            : " - the store's own Inbox"));
        foreach (CorpusPlacementProbe probe in survey.Probes)
        {
            output.WriteLine($"  {probe.Method,-28} target={probe.TargetFolderName}"
                + $" visible={probe.TargetVisible}"
                + $" store={(probe.WroteOutsideTargetStore ? "OTHER" : "target")}"
                + $" landedIn={probe.LandedInFolderName ?? "(unknown)"}"
                + $" parentMatches={probe.ParentIsTargetFolder}"
                + $" inFolderTable={probe.TargetFolderTableContainsIt}"
                + $" sentFlag={probe.SentFlagSet}"
                + $" usable={CorpusPlacement.IsUsable(probe)}"
                + (probe.Error == null ? string.Empty : $" error={probe.Error}"));
        }

        return CorpusPlacement.Choose(survey.Probes);
    }

    /// <summary>
    /// Runs the cross-store residue sweep (<see cref="ComCorpusMailbox.SweepProbeResidueOutsideTarget"/>)
    /// and says what it found - every store but the target, cleared of this corpus's probe items. It runs
    /// before and after the probes, so residue an older build of this tool stranded is cleared by the next
    /// probe, and anything this one strands despite everything is cleared before it returns.
    /// </summary>
    private static void SweepOtherStores(CorpusOptions options, string corpusId, TextWriter output, string when)
    {
        IReadOnlyList<ComCorpusMailbox.ResidueSweep> swept =
            ComCorpusMailbox.SweepProbeResidueOutsideTarget(options.Store!, corpusId);
        if (swept.Count == 0)
        {
            output.WriteLine($"Cross-store residue sweep ({when}): no probe item of '{corpusId}' in any other store.");
            return;
        }

        foreach (ComCorpusMailbox.ResidueSweep line in swept)
        {
            output.WriteLine($"Cross-store residue sweep ({when}): {line.Found.ToString(CultureInfo.InvariantCulture)} probe "
                + $"item(s) of '{corpusId}' found in '{line.Store}', which is NOT the target; "
                + $"{line.Deleted.ToString(CultureInfo.InvariantCulture)} deleted by the two-key rule.");
        }
    }

    private static CorpusDateWriteMethod ReportProbes(IReadOnlyList<CorpusDateProbe> probes, TextWriter output)
    {
        output.WriteLine("== date fidelity probe ==");
        foreach (CorpusDateProbe probe in probes)
        {
            output.WriteLine($"  {probe.Method,-28} requested {CorpusManifest.FormatUtc(probe.RequestedUtc)}"
                + $" wrote {CorpusManifest.FormatUtc(probe.WrittenUtc)}"
                + $" readBack {(probe.ReadBackReceivedUtc == null ? "(unreadable)" : CorpusManifest.FormatUtc(probe.ReadBackReceivedUtc.Value))}"
                + $" daslIn={probe.DaslSelectedInWindow} daslOut={probe.DaslExcludedOutsideWindow}"
                + $" usable={CorpusDateFidelity.IsUsable(probe)}"
                + (probe.Error == null ? string.Empty : $" error={probe.Error}"));
        }

        return CorpusDateFidelity.Choose(probes);
    }

    /// <summary>
    /// The correction the chosen rung needed, if any: the difference between what the probe
    /// asked for and what it had to write to get it. Zero on a store that stores what it is
    /// given.
    /// </summary>
    private static TimeSpan ShiftFrom(IReadOnlyList<CorpusDateProbe> probes, CorpusDateWriteMethod chosen)
    {
        foreach (CorpusDateProbe probe in probes)
        {
            if (probe.Method == chosen && CorpusDateFidelity.IsUsable(probe))
            {
                return probe.WrittenUtc - probe.RequestedUtc;
            }
        }

        return TimeSpan.Zero;
    }

    private static CorpusManifest? LoadManifest(string? path, TextWriter output)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
        {
            return null;
        }

        // NOT File.ReadLines: that overload's FileShare.Read refuses to open a file another
        // handle holds for WRITE, and the caller that matters most - a build reading its own
        // manifest back for the census - is exactly that case. See CorpusManifest.ReadFile.
        CorpusManifest manifest = CorpusManifest.ReadFile(path);
        if (manifest.UnparseableLines.Count > 0)
        {
            output.WriteLine($"  NOTE: {manifest.UnparseableLines.Count} manifest line(s) could not be read "
                + "(the shape an interrupted build leaves). Those items, if any, are not in the teardown allowlist - "
                + "corpus-reindex finds them.");
        }

        return manifest;
    }

    private static StreamWriter OpenManifest(string path, bool writeHeader, CorpusManifestHeader header)
    {
        string? directory = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var writer = new StreamWriter(path, append: !writeHeader);
        if (writeHeader)
        {
            writer.WriteLine(CorpusManifest.RenderLine(header));
            writer.Flush();
        }

        return writer;
    }

    private static string Rate(int items, TimeSpan elapsed)
        => elapsed.TotalSeconds <= 0
            ? "rate unavailable"
            : (items / elapsed.TotalSeconds).ToString("F1", CultureInfo.InvariantCulture) + " items/s";

    private static string FolderName(int folderId) => folderId switch
    {
        3 => "Deleted Items",
        5 => "Sent Items",
        6 => "Inbox",
        23 => "Junk Email",
        _ => "folder " + folderId.ToString(CultureInfo.InvariantCulture),
    };
}
