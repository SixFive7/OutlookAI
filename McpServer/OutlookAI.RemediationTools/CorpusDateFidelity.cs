// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.RemediationTools;

/// <summary>How a corpus item's dates were written.</summary>
public enum CorpusDateWriteMethod
{
    /// <summary>Nothing worked; the item's dates are whatever Outlook stamped on it.</summary>
    None = 0,

    /// <summary>
    /// PropertyAccessor writes of PR_MESSAGE_DELIVERY_TIME (0x0E060040) and PR_CLIENT_SUBMIT_TIME (0x00390040):
    /// the two properties the freshness sweep's DASL filter reads, as <c>urn:schemas:httpmail:datereceived</c>
    /// and <c>urn:schemas:httpmail:date</c>.
    /// </summary>
    PropertyAccessorDates = 1,

    /// <summary>
    /// Assignment of MailItem.ReceivedTime. Tried last, because it can carry the received date only:
    /// MailItem.SentOn is read-only in the object model, so the submit half of the sweep's filter stays unset.
    /// </summary>
    ObjectModel = 3,
}

/// <summary>How the instant that came back compares to the instant that was asked for.</summary>
public enum CorpusDateOffsetVerdict
{
    /// <summary>Read back what was written, within tolerance.</summary>
    Exact = 0,

    /// <summary>
    /// Read back displaced by exactly the machine's UTC offset. The PropertyAccessor is documented to convert a
    /// PT_SYSTIME write from local time and to return UTC, so a UTC value handed to it can land one offset
    /// away. The prober corrects the write by what it saw and probes again.
    /// </summary>
    LocalOffsetApplied = 1,

    /// <summary>Read back something else entirely, or nothing. Unusable.</summary>
    Unusable = 2,
}

/// <summary>The outcome of one attempt to write dates on a throwaway probe item.</summary>
/// <param name="Method">Which rung this probe exercised.</param>
/// <param name="RequestedUtc">The instant the probe asked for.</param>
/// <param name="WrittenUtc">The instant handed to Outlook, which a correction may have moved.</param>
/// <param name="ReadBackReceivedUtc">MailItem.ReceivedTime after re-opening the saved item by EntryID; null when unreadable.</param>
/// <param name="DaslSelectedInWindow">True when a DASL restriction that starts just before the requested instant returned the probe.</param>
/// <param name="DaslExcludedOutsideWindow">True when a DASL restriction that starts after the requested instant did not return the probe.</param>
/// <param name="Error">Why the rung failed, when it did.</param>
public sealed record CorpusDateProbe(
    CorpusDateWriteMethod Method,
    DateTime RequestedUtc,
    DateTime WrittenUtc,
    DateTime? ReadBackReceivedUtc,
    bool DaslSelectedInWindow,
    bool DaslExcludedOutsideWindow,
    string? Error);

/// <summary>
/// Decides, from probe results alone, whether a corpus can carry believable dates.
/// <para>
/// A mail item's received time is not an ordinary property. <c>MailItem.SentOn</c> is read-only, and a message
/// made directly in a folder is an unsent item, which some stores date themselves. Whether a given Outlook
/// build and a given store keep a date in the past can only be settled by writing one item and reading it back.
/// </para>
/// <para>
/// So the builder probes before it builds: one throwaway item per rung, saved, re-opened by EntryID, its
/// ReceivedTime read back, and then selected and not selected by the kind of DASL date restriction the
/// freshness sweep uses. If no rung passes, the build refuses: a corpus whose dates do not select looks exactly
/// like a good one and makes every window measurement meaningless.
/// </para>
/// </summary>
public static class CorpusDateFidelity
{
    /// <summary>
    /// How far the read-back may sit from the request and still count as exact. MAPI keeps PT_SYSTIME at 100
    /// ns, but round trips through the object model and the DASL layer keep whole seconds, so a smaller
    /// difference proves nothing.
    /// </summary>
    public static readonly TimeSpan Tolerance = TimeSpan.FromSeconds(2);

    /// <summary>The rungs, strongest first. The builder takes the first that fully verifies.</summary>
    public static readonly CorpusDateWriteMethod[] Ladder =
    {
        CorpusDateWriteMethod.PropertyAccessorDates,
        CorpusDateWriteMethod.ObjectModel,
    };

    /// <summary>
    /// Classifies the read-back. <paramref name="localOffset"/> is the machine's UTC offset at the requested
    /// instant; with <see cref="TimeSpan.Zero"/>, on a UTC machine, the offset verdict never fires.
    /// </summary>
    public static CorpusDateOffsetVerdict ClassifyOffset(DateTime requestedUtc, DateTime? readBackUtc, TimeSpan localOffset)
    {
        if (readBackUtc == null)
        {
            return CorpusDateOffsetVerdict.Unusable;
        }

        TimeSpan delta = readBackUtc.Value - requestedUtc;
        if (Abs(delta) <= Tolerance)
        {
            return CorpusDateOffsetVerdict.Exact;
        }

        if (localOffset != TimeSpan.Zero
            && (Abs(delta - localOffset) <= Tolerance || Abs(delta + localOffset) <= Tolerance))
        {
            return CorpusDateOffsetVerdict.LocalOffsetApplied;
        }

        return CorpusDateOffsetVerdict.Unusable;
    }

    /// <summary>
    /// What to hand Outlook so the item lands on <paramref name="requestedUtc"/>, given what a first probe
    /// showed. Only the offset verdict changes the value.
    /// </summary>
    public static DateTime CompensatedWriteValue(DateTime requestedUtc, CorpusDateOffsetVerdict verdict, TimeSpan localOffset, DateTime readBackUtc)
    {
        if (verdict != CorpusDateOffsetVerdict.LocalOffsetApplied)
        {
            return requestedUtc;
        }

        // Move the write by the distance the read-back moved, the other way. Taken from the observation and not
        // from an assumed sign, so it is right on either side of the meridian and through a DST change.
        TimeSpan observed = readBackUtc - requestedUtc;
        return requestedUtc - observed;
    }

    /// <summary>
    /// A probe is usable only when all three signals agree: the read-back matched, a DASL restriction covering
    /// the instant returned the item, and one starting after the instant did not. The third separates a real
    /// date from a property that reads back right but does not drive selection, and selection is all the window
    /// measurement depends on.
    /// <para>
    /// The read-back must match what was requested, with no allowance for the offset: a rung whose first
    /// attempt landed one UTC offset away is run again with a corrected write, and that second probe is the one
    /// judged here.
    /// </para>
    /// </summary>
    public static bool IsUsable(CorpusDateProbe probe)
    {
        ArgumentNullException.ThrowIfNull(probe);
        return probe.Error == null
            && probe.DaslSelectedInWindow
            && probe.DaslExcludedOutsideWindow
            && ClassifyOffset(probe.RequestedUtc, probe.ReadBackReceivedUtc, localOffset: TimeSpan.Zero)
                == CorpusDateOffsetVerdict.Exact;
    }

    /// <summary>
    /// The rung to build with: the first in <see cref="Ladder"/> order that fully verified, or
    /// <see cref="CorpusDateWriteMethod.None"/> when none did.
    /// </summary>
    public static CorpusDateWriteMethod Choose(IReadOnlyCollection<CorpusDateProbe> probes) =>
        CorpusProbeLadder.FirstVerified(Ladder, probes, p => p.Method, IsUsable, CorpusDateWriteMethod.None);

    /// <summary>Whether the build may proceed, and what to print either way.</summary>
    public static (bool Proceed, string Message) Decide(CorpusDateWriteMethod chosen, int itemCount)
    {
        if (chosen != CorpusDateWriteMethod.None)
        {
            string caveat = chosen == CorpusDateWriteMethod.ObjectModel
                ? " Submit time (PR_CLIENT_SUBMIT_TIME) is NOT set on this rung, so a filter reading "
                    + "urn:schemas:httpmail:date alone will not see these items; the sweep reads both, so it will."
                : string.Empty;
            return (true, $"Date fidelity: VERIFIED via {chosen}. Received dates drive DASL selection." + caveat);
        }

        // An item whose delivery time the folder table does not carry is selected by no window at all. The
        // message says that as a count, because "the dates are wrong" reads as "all items are recent", which
        // would still be a usable worst case for the sweep.
        return (false, "Date fidelity: NOT ACHIEVABLE on this store. No write method placed an item in the past "
            + "and had a DASL date restriction select it. The freshness sweep selects with "
            + "(datereceived >= X) OR (date >= X), so items whose delivery time the folder table does not carry "
            + "are not selected by ANY window - they are invisible to the sweep, not merely mis-dated. This is "
            + "NOT 'an all-recent corpus', which would at least be the sweep's worst case: a sweep would select "
            + $"0 of {itemCount.ToString("N0", CultureInfo.InvariantCulture)} items, and both a 7-day and a "
            + "60-day window would return nothing. Refusing to build.");
    }

    private static TimeSpan Abs(TimeSpan value) => value < TimeSpan.Zero ? -value : value;
}
