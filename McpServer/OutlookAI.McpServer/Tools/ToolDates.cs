// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// The moments a caller gives a tool, as <c>after</c> and <c>before</c>: one rule for every tool. A date, or a date and a time, in the ISO order
/// of year, month and day, so that no value can be read in two ways. Without an offset it is the wall time of this PC, as the user means it.
/// </summary>
internal static class ToolDates
{
    private static readonly string[] Forms =
        ["yyyy-MM-dd", "yyyy-MM-ddTHH:mm", "yyyy-MM-ddTHH:mm:ss.FFFFFFF", "yyyy-MM-dd HH:mm", "yyyy-MM-dd HH:mm:ss.FFFFFFF"];

    private static readonly string[] FormsWithAnOffset = Array.ConvertAll(Forms, form => form + "K");

    /// <summary>
    /// The time zone this PC has now. .NET keeps the one the process began with, and a chat can be open while somebody travels.
    /// </summary>
    internal static TimeZoneInfo PcZone
    {
        get
        {
            TimeZoneInfo.ClearCachedData();
            return TimeZoneInfo.Local;
        }
    }

    /// <summary>
    /// The moment <c>after</c> stands for, in UTC; null for none. <paramref name="pcZone"/> is the zone of one without an offset: the tools give
    /// <see cref="PcZone"/>, and a test a zone of its own.
    /// </summary>
    internal static DateTime? After(string? value, TimeZoneInfo pcZone) => ToUtc(value, "after", pcZone, offsets => offsets.Max());

    /// <summary>The same of <c>before</c>.</summary>
    internal static DateTime? Before(string? value, TimeZoneInfo pcZone) => ToUtc(value, "before", pcZone, offsets => offsets.Min());

    /// <param name="ofTwo">
    /// Which offset counts for a time that comes twice, when summer time ends: the one that leaves nothing out, so that <c>after</c> begins at the
    /// first of the two and <c>before</c> ends at the second.
    /// </param>
    private static DateTime? ToUtc(string? value, string name, TimeZoneInfo pcZone, Func<TimeSpan[], TimeSpan> ofTwo)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        string text = value.Trim();
        if (DateTime.TryParseExact(text, Forms, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime wallTime))
        {
            return pcZone.IsAmbiguousTime(wallTime)
                ? DateTime.SpecifyKind(wallTime - ofTwo(pcZone.GetAmbiguousTimeOffsets(wallTime)), DateTimeKind.Utc)
                : ComDateValue.FromItemValue(wallTime, pcZone);
        }

        if (DateTimeOffset.TryParseExact(text, FormsWithAnOffset, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out DateTimeOffset moment))
        {
            return moment.UtcDateTime;
        }

        throw new ArgumentException(
            "'" + name + "' has to be a date in the form 2026-07-01, or with a time 2026-07-01T08:00, which is read in this PC's time zone. "
            + "With an offset it is 2026-07-01T08:00:00Z or 2026-07-01T08:00:00+02:00. This is neither: " + value);
    }
}
