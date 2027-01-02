// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>
/// Parsed command line for the corpus commands. <c>--allow-store</c> can be repeated and does not take a
/// comma-separated list: it is the guard that decides whether tens of thousands of items may be written into a
/// mailbox, and a store's name may have a comma in it.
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
    /// The windows a freshness check judges the corpus against, in days. Repeatable; empty means
    /// <see cref="CorpusPlan.MeasurementWindowDays"/>.
    /// </summary>
    public List<int> Windows { get; } = new();

    /// <summary>Actually write; without it every command that would write is a dry run.</summary>
    public bool Execute { get; private set; }

    /// <summary>
    /// Build a curated fixture population and not the measurement corpus: <c>hub</c>, <c>bystander</c> or
    /// <c>identity</c>. The population is addressed to the owner of <see cref="Store"/>, so its plan needs
    /// <c>--store</c> even for the pure commands, and the kind fixes its item count. See
    /// <see cref="CorpusPopulation"/>.
    /// </summary>
    public CorpusPopulationKind? Population { get; private set; }

    /// <summary>
    /// How long <c>corpus-indexed</c> keeps asking the index before it gives up, in seconds. Zero, the default,
    /// asks once. The indexer takes minutes over a freshly built population, and only works while Outlook runs.
    /// </summary>
    public int WaitSeconds { get; private set; }

    /// <summary>
    /// <c>--all-kinds</c>: the hub or bystander population with appointments, contacts and tasks, as on the
    /// indexed guest (<see cref="CorpusPlanOptions.IncludeAllKinds"/>). Part of the shape key, so every verb
    /// that reads such a population's manifest - teardown, census, reindex, the index wait - needs it too, and
    /// a verb without it is refused as another population.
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
                "--anchor <yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ> is required. It is not defaulted to today: an "
                + "anchor taken from the clock would move with every rebuild, and the same seed would stop meaning "
                + "the same corpus.");
        }

        if (Population == null)
        {
            if (AllKinds)
            {
                throw new ArgumentException(
                    "--all-kinds needs --population hub or bystander: the measurement corpus carries no undated item.");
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
            IncludeAllKinds = AllKinds,
        };
    }

    private void SetFlag(string name)
    {
        switch (name.ToLowerInvariant())
        {
            case "all-kinds":
                AllKinds = true;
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
            case "window":
                Windows.Add(int.Parse(value, CultureInfo.InvariantCulture));
                break;
            case "wait-seconds":
                WaitSeconds = Math.Max(0, int.Parse(value, CultureInfo.InvariantCulture));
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
    /// Reads the anchor as UTC under the invariant culture. A parse under the machine's own culture can read a
    /// date as another day, and a local-time anchor would move the whole corpus when the VM's time zone or DST
    /// changed.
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
/// The corpus commands of the operator console. Each prints what it decided before it does anything, and writes
/// only after <c>--execute</c>.
/// </summary>
public static class CorpusCommands
{
    /// <summary>
    /// <c>corpus-plan</c>: prints what the corpus would be. Pure: no Outlook, no store, no writes. Run it
    /// first, because a mistake found here costs nothing and a build takes hours.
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
    /// How many ordinals a command works over. A measurement corpus takes <c>--count</c>, which is required. A
    /// population fixes its own count, because which ordinal is threaded and which carries which attachment is
    /// part of its structure: <c>--count</c> may be left out, and another number is refused.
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
    /// Renders a plan report, for <c>corpus-plan</c> and for the start of a build. Numbers are formatted under
    /// the invariant culture, because this output is compared with another machine's.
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
            // Only when there are any: a measurement corpus has none.
            output.WriteLine("  undated               : " + report.UndatedItems.ToString("N0", invariant)
                + "  (no received date - in the folder counts, in none of the date lines above)");
        }

        WritePopulationReport(plan, report, output);
    }

    /// <summary>
    /// What a population carries beyond the corpus basics, for the plan sheet: who owns it, its conversations
    /// and attachments, and, for the hub, the values the live-test settings must name, so that an operator
    /// copies them from the plan.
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
                    ? "none - built without them: a PST gives these kinds a delivery time, and Outlook will not remove it"
                    : "none")
                : string.Join(", ", undatedKinds.Select(k => k.Key + "=" + k.Value.ToString(invariant)))
                    + (population.UndatedCriterion == CorpusUndatedCriterion.IndexDatesAsPlanned
                        ? " - the contacts UNDATED in the index for LiveOrderKeyCollationTests, the appointments and tasks DATED "
                            + "at planned instants older than every mail item, from "
                            + CorpusManifest.FormatUtc(Enumerable.Range(1, plan.FixedItemCount ?? 0)
                                .Select(o => population.PlannedDeliveryUtc(o)).Where(d => d != null).Max()!.Value)
                            + " back"
                        : " - no delivery time, for LiveOrderKeyCollationTests")));
        if (population.SubjectOnlyProbe != null)
        {
            CorpusSubjectOnlyProbe probe = population.SubjectOnlyProbe;
            output.WriteLine("  subjectOnlyProbe      : folderPath=" + probe.FolderPath + ", subjectTerm=" + probe.SubjectTerm
                + ", senderFragment=" + probe.SenderFragment + ", storeDisplayName=<this store>");
        }
    }

    /// <summary>
    /// <c>corpus-probe</c>: settles whether this store accepts mail placed and dated as the plan wants, and
    /// prints every rung's result. Creates and deletes a handful of throwaway items and nothing else. A build
    /// runs the same probes itself.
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

        // Probe items an earlier run left in another store are cleared before anything new is written.
        SweepOtherStores(options, planOptions.CorpusId, output, "before the probes");

        // The sweep after the probes runs also when a probe throws: that is the run that can leave something in
        // another store.
        try
        {
            // Placement first, and the date probe uses what verified: a date probed on an item filed in another
            // folder than the one queried cannot tell "the date does not drive selection" from "the item is not
            // in this folder".
            CorpusPlacementSurvey survey = ComCorpusMailbox.ProbePlacement(options.Store!, planOptions.CorpusId);
            CorpusPlacementMethod placement = ReportPlacementProbes(survey, output);
            (bool placementOk, string placementMessage) = CorpusPlacement.Decide(
                placement, Math.Max(options.Count, 1), survey.Probes, survey.TargetIsDefaultStore);
            output.WriteLine(placementMessage);

            DateTime probeInstant = planOptions.AnchorUtc.AddDays(-30);
            IReadOnlyList<CorpusDateProbe> probes =
                ComCorpusMailbox.ProbeDateFidelity(options.Store!, planOptions.CorpusId, probeInstant, placement);
            CorpusDateWriteMethod chosen = ReportProbes(probes, output);
            (bool dateOk, string message) =
                CorpusDateFidelity.Decide(chosen, Math.Max(options.Count, 1));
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
    /// Runs the undated probe for every undated kind the population carries, and reports it. Shared by
    /// <c>corpus-probe</c> and <c>corpus-build</c>. A population with no undated item probes nothing.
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

        // An all-kinds population: the appointment and the task get a delivery time the way the build gives
        // each its planned instant - the youngest instant the plan uses - and must read it back. The contact
        // keeps the delivery time a PST gives it and Outlook will not remove.
        if (plannedDelivery != null)
        {
            output.WriteLine("  held to the INDEX kind by kind: the appointment and the task are DATED "
                + CorpusManifest.FormatUtc(plannedDelivery.Value) + " after their first save and read back; the contact keeps the "
                + "store's delivery time, unjudged - corpus-indexed checks both in the index");
        }

        IReadOnlyList<CorpusUndatedProbe> probes = ComCorpusMailbox.ProbeUndated(
            options.Store!, plan.Options.CorpusId, kinds,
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
    /// Every probe <c>corpus-build</c> runs before it writes a corpus item - placement, dates, and for a
    /// population its enrichment and undated kinds - each printed, the first refusal ending it. False means
    /// that nothing is to be built.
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
            placement, count, survey.Probes, survey.TargetIsDefaultStore);
        output.WriteLine(placementMessage);
        if (!placementOk)
        {
            return false;
        }

        DateTime probeInstant = planOptions.AnchorUtc.AddDays(-30);
        probes = ComCorpusMailbox.ProbeDateFidelity(options.Store!, planOptions.CorpusId, probeInstant, placement);
        chosen = ReportProbes(probes, output);
        (bool proceed, string message) = CorpusDateFidelity.Decide(chosen, count);
        output.WriteLine(message);
        if (!proceed)
        {
            return false;
        }

        // A population is built only where one throwaway item proved that every one of its own writes lands:
        // sender, the owner as a resolved recipient, attachment and conversation index. No override, like the
        // store guard: the live tests would misread a population that misses any of them.
        if (planOptions.Population != null)
        {
            (bool enrichmentOk, string enrichmentMessage) = ProbeEnrichment(options, planOptions, placement, output);
            output.WriteLine(enrichmentMessage);
            if (!enrichmentOk)
            {
                return false;
            }

            // And one throwaway item of every undated kind the population carries: that it lands in its own
            // folder of the target store, keeps its tag, and has the date, or none, that the population's
            // criterion asks for.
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
    /// <c>corpus-build</c>: creates the corpus. Vets the store, prints the plan, and only with <c>--execute</c>
    /// probes placement and dates and then writes. Resumable: it builds the ordinals the manifest does not
    /// record yet, so running it again after an interruption continues, and after completion does nothing.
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

        // Every probe below writes throwaway items, and one that fails can leave its item in another store's
        // Drafts. So every store but the target is swept of this corpus's probe items before the probes and
        // again after them, whether they passed or not.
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

        // Closed before the census below, which reads this manifest back and should read a finished file.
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
                    // Flushed per item: a build runs for hours and can be interrupted, and an item without its
                    // line is one nothing can ever delete. A flush costs nothing beside a COM item write.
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

        // No failure while creating items does not mean that the corpus is there: Outlook can have filed every
        // item elsewhere. The census scans the store and compares it with the plan, and decides the exit code
        // together with the failure count.
        bool clean = RunCensusPass(options, plan, count, output);
        return outcome.Failed == 0 && clean ? 0 : 1;
    }

    /// <summary>
    /// <c>corpus-census</c>: read-only. Scans the store and says whether the corpus there is the one the plan
    /// describes: right count, right folders, one copy each, nothing stranded in Drafts or the Outbox. A build
    /// runs it on itself. For a population it also reads every item back and checks the sender, recipients,
    /// attachments and conversation the plan gave it.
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

        // A population also has to carry what its tests read, and the census cannot tell an item from which
        // Outlook declined a write from a good one. So every item is read back, by the manifest's EntryIDs;
        // without a manifest there is nothing to read back by, and that is a fault.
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
    /// The values a test guest's settings must carry, <c>probeTerm</c> and the <c>subjectOnlyProbe</c> block,
    /// printed by the build and the census of a hub population so that they can be copied.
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
    /// <c>corpus-verify</c>: pure. Reads the manifest, works out what shift the store carries, and says whether
    /// the corpus can still answer the questions it exists for (<see cref="CorpusFreshness"/>). No Outlook, no
    /// store, nothing written, so it can run anywhere.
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
            CorpusFreshness.DeriveAppliedShift(plan, manifest, out int agreeing, out int dated);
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
    /// <c>corpus-teardown</c>: removes exactly what the manifest records, then whatever those deletions turned
    /// into. Refuses without a manifest: the mailbox-safety rules forbid deleting by subject alone, and there
    /// is no flag for it.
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

        // A population's undated items live in the Calendar, Contacts and Tasks. The scans below walk those
        // folders only when they know the population.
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
            // Reported in place of the counts: nothing was attempted, and "considered 0, deleted 0" would read
            // as a corpus that was already gone.
            output.WriteLine(LegacyCorpusRefusal(outcome.LegacyTagged));
            return 1;
        }

        output.WriteLine(TeardownLine(outcome));
        output.WriteLine($"Post-teardown scan finds {outcome.RemainingInStore:N0} corpus item(s) remaining (expected 0).");

        // And every other store this corpus's probes could have written into. A probe item is never in the
        // manifest, so the teardown above cannot reach one that a probe left outside the target.
        SweepOtherStores(options, planOptions.CorpusId, output, "teardown");
        return outcome.RemainingInStore == 0 && outcome.Failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// The counts a teardown ends with. The folders are said to be moved: in a data file, deleting a folder
    /// moves it to Deleted Items.
    /// </summary>
    public static string TeardownLine(ComCorpusMailbox.TeardownOutcome outcome)
        // Invariant here and not through Program.Main's culture, because a test compares this text and a test
        // host runs under the machine's own culture.
        => string.Create(
            CultureInfo.InvariantCulture,
            $"Teardown: considered {outcome.Considered:N0}, deleted {outcome.Deleted:N0}, refused by rule {outcome.RefusedByRule:N0}, "
            + $"already gone {outcome.AlreadyGone:N0}, failed {outcome.Failed:N0}, "
            + $"folders moved to Deleted Items {outcome.FoldersMoved}.");

    /// <summary>
    /// What a command says when the store holds a corpus under the live tier's artifact tag. One sentence for
    /// the three commands that can meet it.
    /// </summary>
    public static string LegacyCorpusRefusal(int legacyTagged)
        // Invariant here, for the reason TeardownLine gives.
        => $"REFUSING: {legacyTagged.ToString("N0", CultureInfo.InvariantCulture)} item(s) in this store carry the tag "
            + $"'{CorpusPlan.LegacySubjectTag}', the live tests' own, instead of '{CorpusPlan.SubjectTag}'. This tool "
            + "deletes only what carries the second, so it cannot remove those items. A corpus lives in its own local "
            + ".pst: delete that file and build a fresh corpus.";

    /// <summary>
    /// How often <c>corpus-indexed</c> asks the index again while it waits. The indexer takes minutes over a
    /// population of a few dozen items; asking more often only adds load.
    /// </summary>
    public static readonly TimeSpan IndexedPollInterval = TimeSpan.FromSeconds(15);

    /// <summary>
    /// <c>corpus-indexed</c>: read-only, and it never opens Outlook. It asks the Windows Search index, the way
    /// the product does, whether every item of a population has a row there, and with <c>--wait-seconds</c>
    /// keeps asking until it has or the time is up. Exit 0 only when the whole population is indexed.
    /// <para>
    /// The hub rebuild of a live run (<c>Testbed/guest/Reset-HubPopulation.ps1</c>) waits on it: every index
    /// test reads the hub, and a run started before the indexer is done measures half of it. The received dates
    /// are compared with the store's, and a systematic difference is printed with its size
    /// (<see cref="CorpusIndexCoverage"/>).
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

        // Monotonic: the wait is a duration, and a clock step on the guest must not end it early or stretch it.
        // T1/LiveTierClockDriftTests holds the live tier to the same rule.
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
    /// One pass of <see cref="RunIndexed"/>: finds the store's index scope, by the 2000-row sample and then by
    /// mail addressed to it, as the live tier does, and reads every message row under it whose subject parses
    /// as this population's.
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
    /// <c>corpus-reindex</c>: walks the store, which it only reads, finds every item whose subject parses as
    /// this corpus's, and writes a fresh manifest of what it found: the recovery for a lost or truncated
    /// manifest. A command of its own and not something teardown does by itself, so that somebody can look at
    /// the file first.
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
            // No manifest is written for a corpus teardown will not accept.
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
            // The created folders first, as a build writes them: teardown removes a folder only when the
            // manifest records its EntryID, so a manifest without them would leave every folder the build made.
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
    /// The header a manifest opens with: the plan it was built from and the store it was built in, then how
    /// dates were written and items placed.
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

    /// <summary>
    /// The gate of every command that opens a store: the caller's allowlist, four independent COM facts that say the
    /// target is a local .pst, and a profile with no mail accounts. Prints the verdict either way.
    /// </summary>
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

        // The profile's name comes first, because it says whether the rest of the line is about the store the
        // operator has in mind - see CorpusSafety.Explain.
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
    /// Prints every placement rung's result and returns the one to build with. When a rung fails, "landedIn"
    /// says where the store put the item.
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
    /// Runs the cross-store residue sweep (<see cref="ComCorpusMailbox.SweepProbeResidueOutsideTarget"/>),
    /// which clears every store but the target of this corpus's probe items, and says what it found. It runs
    /// before and after the probes, so what one run leaves the next one clears.
    /// </summary>
    private static void SweepOtherStores(CorpusOptions options, string corpusId, TextWriter output, string when)
    {
        foreach (string line in OtherStoreSweepLines(
            ComCorpusMailbox.SweepProbeResidueOutsideTarget(options.Store!, corpusId), corpusId, when))
        {
            output.WriteLine(line);
        }
    }

    /// <summary>
    /// What the sweep of the other stores says: what it found in each, and each place it could not read. "No
    /// probe item in any other store" is said only when it read them all.
    /// </summary>
    public static IReadOnlyList<string> OtherStoreSweepLines(
        IReadOnlyList<ComCorpusMailbox.ResidueSweep> swept, string corpusId, string when)
    {
        ArgumentNullException.ThrowIfNull(swept);
        string head = $"Cross-store residue sweep ({when}): ";
        var lines = new List<string>();
        foreach (ComCorpusMailbox.ResidueSweep store in swept.Where(s => s.Found > 0))
        {
            lines.Add(head + $"{store.Found.ToString(CultureInfo.InvariantCulture)} probe "
                + $"item(s) of '{corpusId}' found in '{store.Store}', which is NOT the target; "
                + $"{store.Deleted.ToString(CultureInfo.InvariantCulture)} deleted by the two-key rule.");
        }

        string[] unread = swept.SelectMany(s => s.Unread.Select(what => $"'{s.Store}': {what}")).ToArray();
        if (lines.Count == 0)
        {
            lines.Add(head + (unread.Length == 0
                ? $"no probe item of '{corpusId}' in any other store."
                : $"no probe item of '{corpusId}' in what it could read of the other stores."));
        }

        lines.AddRange(unread.Select(what => head + "NOT READ, so a probe item there would not be known - " + what));
        return lines;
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
    /// The correction the chosen rung needed: the difference between what the probe wrote and what it asked
    /// for. Zero on a store that stores what it is given.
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

        // Not File.ReadLines, which refuses a file that another handle holds open for write - see
        // CorpusManifest.ReadFile.
        CorpusManifest manifest = CorpusManifest.ReadFile(path);
        if (manifest.UnparseableLines.Count > 0)
        {
            output.WriteLine($"  NOTE: {manifest.UnparseableLines.Count} manifest line(s) could not be read "
                + "(the shape an interrupted build leaves). Those items, if any, are not in the teardown allowlist - "
                + "corpus-reindex finds them.");
        }

        return manifest;
    }

    /// <summary>
    /// Opens the manifest for the records of a build: a new one with its header, or an existing one to go on
    /// with. A build that was cut off can leave half a line at its end, and the next record written behind it
    /// would be as unreadable as that half; so the line is ended first.
    /// </summary>
    public static StreamWriter OpenManifest(string path, bool writeHeader, CorpusManifestHeader header)
    {
        string? directory = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        bool cutOff = !writeHeader && EndsInsideALine(path);
        var writer = new StreamWriter(path, append: !writeHeader);
        if (writeHeader)
        {
            writer.WriteLine(CorpusManifest.RenderLine(header));
            writer.Flush();
        }
        else if (cutOff)
        {
            writer.WriteLine();
            writer.Flush();
        }

        return writer;
    }

    private static bool EndsInsideALine(string path)
    {
        using FileStream file = File.OpenRead(path);
        if (file.Length == 0)
        {
            return false;
        }

        file.Seek(-1, SeekOrigin.End);
        return file.ReadByte() != '\n';
    }

    private static string Rate(int items, TimeSpan elapsed)
        => elapsed.TotalSeconds <= 0
            ? "rate unavailable"
            : (items / elapsed.TotalSeconds).ToString("F1", CultureInfo.InvariantCulture) + " items/s";
}
