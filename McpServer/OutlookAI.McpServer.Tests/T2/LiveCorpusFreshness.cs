// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The made-up mail of a fixed plan (the corpus) that this machine holds, from the settings, so that the live tests can
/// prove that it still answers before they measure on it. Every field is needed: the seed and the anchor give the plan, and
/// the manifest says what was put in the store.
/// </summary>
public sealed class CorpusSettings
{
    /// <summary>Display name of the store the corpus lives in.</summary>
    public string StoreDisplayName { get; set; } = string.Empty;

    /// <summary>The corpus's manifest, as given to <c>corpus-build --manifest</c>.</summary>
    public string ManifestPath { get; set; } = string.Empty;

    /// <summary>The corpus's id, which every subject carries.</summary>
    public string CorpusId { get; set; } = string.Empty;

    /// <summary>The generator seed.</summary>
    public long Seed { get; set; }

    /// <summary>The moment the corpus was generated against, ISO-8601 UTC; never the clock.</summary>
    public string AnchorUtc { get; set; } = string.Empty;

    /// <summary>How many ordinals the corpus holds.</summary>
    public int ItemCount { get; set; }

    /// <summary>
    /// The windows, in days, that this machine's tests ask about; empty means those of the plan. Only these have to hold
    /// mail: a machine whose tests never ask for one day is not refused because that day is empty.
    /// </summary>
    public List<int> WindowDays { get; set; } = new();

    /// <summary>Whether everything that the check needs is there.</summary>
    public bool IsComplete
        => !string.IsNullOrWhiteSpace(StoreDisplayName)
            && !string.IsNullOrWhiteSpace(ManifestPath)
            && !string.IsNullOrWhiteSpace(CorpusId)
            && !string.IsNullOrWhiteSpace(AnchorUtc)
            && ItemCount > 0;
}

/// <summary>
/// Refuses to run the live tests on a corpus that is too old for the windows they ask about.
/// <para>
/// A corpus is generated against a fixed moment, and a test that asks for "the last N days" goes by the clock. Weeks later
/// its window is empty, and the test still passes, because nothing is a right answer about an empty window: it would measure
/// nothing and say that it did.
/// </para>
/// <para>
/// The age belongs to the machine and not to one test, and a test cannot tell a window that ran empty from one that is meant
/// to be empty. So this is asked once, before the first test, and refuses them all. Building a corpus again is up to a
/// person, never to a test.
/// </para>
/// <para>
/// It reads only the manifest, not the mailbox, because it has to run before anything starts Outlook.
/// </para>
/// </summary>
public static class LiveCorpusFreshness
{
    private static readonly object Gate = new();
    private static bool _checked;

    /// <summary>
    /// Proves that the corpus can answer its windows, or throws and says how to repair it. Once per process; nothing happens
    /// on a machine whose settings name no corpus.
    /// </summary>
    public static void EnsureFresh(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        lock (Gate)
        {
            if (_checked)
            {
                return;
            }

            CorpusSettings? corpus = settings.Corpus;
            if (corpus == null)
            {
                _checked = true;
                return;
            }

            CorpusFreshnessReport report = Evaluate(corpus, DateTime.UtcNow);
            (bool proceed, string message) = CorpusFreshness.Decide(report);
            Console.WriteLine("[corpus] " + message);
            if (!proceed)
            {
                throw new InvalidOperationException(
                    "The live tier refuses to run against this corpus. " + message
                    + " Nothing was read from the mailbox to reach this conclusion - it is derived from the "
                    + "manifest at '" + corpus.ManifestPath + "' and the plan the corpus was generated from."
                    + " On a FROZEN Outlook guest (Testbed/testbed.json frozenClocks) its windows never empty, so this "
                    + "means the guest's clock left its frozen instant - a restart or cold boot after the restore, or time "
                    + "sync turned back on: restore its frozen checkpoint rather than rebuilding the corpus "
                    + "(Testbed/host/Set-GuestClockFrozen.ps1 -Verify says how far the clock moved).");
            }

            _checked = true;
        }
    }

    /// <summary>The check itself, with its clock as an argument, so that a test can ask it for any moment.</summary>
    public static CorpusFreshnessReport Evaluate(CorpusSettings corpus, DateTime asOfUtc)
    {
        ArgumentNullException.ThrowIfNull(corpus);
        if (!corpus.IsComplete)
        {
            throw new InvalidOperationException("The corpus settings block is incomplete.");
        }

        if (!File.Exists(corpus.ManifestPath))
        {
            throw new InvalidOperationException(
                $"The corpus manifest '{corpus.ManifestPath}' does not exist, so nothing can say whether the "
                + "corpus is still measurable - and without it the corpus could not be torn down either. It is "
                + "the one file that must survive a VM rebuild.");
        }

        DateTime anchor = CorpusManifest.ParseUtc(corpus.AnchorUtc)
            ?? throw new InvalidOperationException(
                $"The corpus anchor '{corpus.AnchorUtc}' is not an instant. Use yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ.");

        var plan = new CorpusPlan(new CorpusPlanOptions(corpus.CorpusId, corpus.Seed, anchor));
        CorpusManifest manifest = CorpusManifest.Parse(File.ReadLines(corpus.ManifestPath));
        (TimeSpan applied, bool provable) =
            CorpusFreshness.DeriveAppliedShift(plan, manifest, out int agreeing, out int dated);
        Console.WriteLine(string.Format(
            CultureInfo.InvariantCulture,
            "[corpus] manifest '{0}': {1:N0} item(s), {2:N0} dated, {3:N0} agreeing on the applied shift.",
            corpus.ManifestPath,
            manifest.Items.Count,
            dated,
            agreeing));

        return CorpusFreshness.Evaluate(
            plan,
            corpus.ItemCount,
            applied,
            asOfUtc,
            corpus.WindowDays.Count > 0 ? corpus.WindowDays : null,
            provable);
    }
}
