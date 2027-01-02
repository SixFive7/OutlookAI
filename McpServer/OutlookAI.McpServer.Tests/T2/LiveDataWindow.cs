// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>A window of received dates that a live test asks the index for.</summary>
/// <param name="OnOrAfterUtc">The window's start, inclusive.</param>
/// <param name="BeforeUtc">Its end, exclusive; null for "up to now", which only a window by the clock has.</param>
/// <param name="Basis">What it goes by, for the test's output.</param>
public sealed record LiveDateWindow(DateTime OnOrAfterUtc, DateTime? BeforeUtc, string Basis);

/// <summary>
/// Ties a live test's window of dates to the mail on the machine when that is a corpus with a fixed anchor, and to the clock
/// when it is not.
/// <para>
/// <c>LiveIndexSearchTests.ProbeParity_DateRangeQuery_HitsUnder2s</c> times a query over dates. With a window by the clock
/// it would match the corpus's mail only while that is younger than the window, and after that still pass, on a few dozen
/// other rows, and time nothing. Tied to the anchor it asks for the same rows every time: the 30 days before it hold 24,596
/// of the indexed guest's corpus (<c>Testbed/testbed.json</c>, <c>selectedByWindowDays</c>).
/// </para>
/// <para>
/// A machine whose settings name no corpus has mail that keeps coming in, and there the last N days of the clock are the
/// right window. <c>T1/LiveDataWindowTests</c> has every case.
/// </para>
/// </summary>
public static class LiveDataWindow
{
    /// <summary>The <paramref name="days"/> days before the corpus's anchor; without a corpus, those before <paramref name="nowUtc"/>.</summary>
    public static LiveDateWindow Before(CorpusSettings? corpus, int days, DateTime nowUtc)
    {
        if (days <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(days), days, "A date window is at least one day wide.");
        }

        CultureInfo invariant = CultureInfo.InvariantCulture;
        if (corpus != null && !string.IsNullOrWhiteSpace(corpus.AnchorUtc))
        {
            // An anchor that cannot be read is refused. The clock in its place would give the window that runs empty, and
            // say nothing.
            DateTime anchor = CorpusManifest.ParseUtc(corpus.AnchorUtc)
                ?? throw new InvalidOperationException(
                    $"The corpus anchor '{corpus.AnchorUtc}' is not an instant, so no window can be anchored to it. "
                    + "Use yyyy-MM-dd or yyyy-MM-ddTHH:mm:ssZ - the corpus manifest's header line says which.");
            return new LiveDateWindow(
                anchor.AddDays(-days),
                anchor,
                string.Format(
                    invariant,
                    "the {0} days before corpus '{1}''s anchor {2} - the data's, not the clock's",
                    days,
                    corpus.CorpusId,
                    CorpusManifest.FormatUtc(anchor)));
        }

        DateTime now = DateTime.SpecifyKind(nowUtc, DateTimeKind.Utc);
        return new LiveDateWindow(
            now.AddDays(-days),
            null,
            string.Format(invariant, "the last {0} days of this machine's clock - it declares no corpus", days));
    }
}
