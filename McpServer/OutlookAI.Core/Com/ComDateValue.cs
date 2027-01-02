// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The one place that decides which time zone a date from Outlook is in.
    /// <para>
    /// COM hands over every date with <see cref="DateTimeKind.Unspecified"/>, whether it is UTC or the PC's own time, so the
    /// value cannot tell. What tells is where it was read: in a folder's table (<see cref="FromTableValue(object?, string)"/>) or
    /// on an opened item (<see cref="FromItemValue(DateTime?)"/>). A wrong choice gives a time that is off by the PC's distance
    /// from UTC, which is easily overlooked; that is why the two have names of their own and not one method with a flag.
    /// </para>
    /// </summary>
    public static class ComDateValue
    {
        /// <summary>
        /// A value from a <c>Table</c> column that was added by a namespace name (<c>urn:schemas:...</c>,
        /// <c>http://schemas.microsoft.com/mapi/...</c>), as UTC. Null for anything that is not a date, which is what a row
        /// without the property gives.
        /// <para>
        /// A table gives a date in the zone that the spelling of its column asks for. On Office LTSC 2024, on a PC at UTC+2, the
        /// rows of one folder read 11:44 under <c>urn:schemas:httpmail:datereceived</c> and 13:44 under <c>ReceivedTime</c>, for
        /// a mail that arrived at 11:44 UTC. So for a column added by its built-in name, use
        /// <see cref="FromTableValue(object?, string)"/>.
        /// </para>
        /// </summary>
        public static DateTime? FromTableValue(object? value)
        {
            if (!(value is DateTime moment))
            {
                return null;
            }

            if (moment.Kind == DateTimeKind.Utc)
            {
                return moment;
            }

            if (moment.Kind == DateTimeKind.Local)
            {
                return moment.ToUniversalTime();
            }

            return DateTime.SpecifyKind(moment, DateTimeKind.Utc);
        }

        /// <summary>
        /// A value from a <c>Table</c> column, as UTC: a namespace name gives UTC, a built-in name such as <c>ReceivedTime</c>
        /// gives the PC's own time. See <see cref="FromTableValue(object?)"/>.
        /// </summary>
        /// <param name="value">The row's value for the column.</param>
        /// <param name="columnProperty">The spelling the column was added under, exactly as passed to <c>Columns.Add</c>.</param>
        public static DateTime? FromTableValue(object? value, string columnProperty)
        {
            return FromTableValue(value, columnProperty, TimeZoneInfo.Local);
        }

        /// <summary>
        /// <see cref="FromTableValue(object?, string)"/> with the PC's zone as a parameter, so that a test does not depend on the
        /// PC it runs on.
        /// </summary>
        public static DateTime? FromTableValue(object? value, string columnProperty, TimeZoneInfo localZone)
        {
            if (columnProperty == null)
            {
                throw new ArgumentNullException(nameof(columnProperty));
            }

            if (localZone == null)
            {
                throw new ArgumentNullException(nameof(localZone));
            }

            if (!(value is DateTime moment))
            {
                return null;
            }

            return IsNamespaceReference(columnProperty) && moment.Kind != DateTimeKind.Local
                ? DateTime.SpecifyKind(moment, DateTimeKind.Utc)
                : FromItemValue(moment, localZone);
        }

        /// <summary>
        /// True when a column's spelling is a namespace name - a DAV <c>urn:</c> name or a MAPI
        /// <c>http://schemas.microsoft.com/...</c> tag - and not a built-in property name.
        /// </summary>
        public static bool IsNamespaceReference(string columnProperty)
        {
            if (columnProperty == null)
            {
                throw new ArgumentNullException(nameof(columnProperty));
            }

            return columnProperty.StartsWith("urn:", StringComparison.OrdinalIgnoreCase)
                || columnProperty.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                || columnProperty.StartsWith("https://", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// A date read on an opened item (<c>MailItem.ReceivedTime</c> and the like), as UTC: the object model gives the PC's own
        /// time.
        /// </summary>
        public static DateTime? FromItemValue(DateTime? value)
        {
            return FromItemValue(value, TimeZoneInfo.Local);
        }

        /// <summary>
        /// <see cref="FromItemValue(DateTime?)"/> with the zone as a parameter: on a PC at UTC nothing is converted, so a test
        /// that took the PC's zone could not see whether the conversion happens there.
        /// <para>
        /// The result is that of <c>DateTime.ToUniversalTime</c> in that zone: a time that the clocks skip in spring does not
        /// throw, one that comes twice in autumn is taken as standard time, and a result outside the range of
        /// <see cref="DateTime"/> becomes its first or last moment.
        /// </para>
        /// </summary>
        /// <param name="value">The item's wall time, as COM handed it over.</param>
        /// <param name="localZone">The zone that wall time is in.</param>
        public static DateTime? FromItemValue(DateTime? value, TimeZoneInfo localZone)
        {
            if (localZone == null)
            {
                throw new ArgumentNullException(nameof(localZone));
            }

            if (!value.HasValue)
            {
                return null;
            }

            DateTime moment = value.Value;
            if (moment.Kind == DateTimeKind.Utc)
            {
                return moment;
            }

            DateTime wallTime = DateTime.SpecifyKind(moment, DateTimeKind.Unspecified);
            long utcTicks = wallTime.Ticks - localZone.GetUtcOffset(wallTime).Ticks;
            if (utcTicks < DateTime.MinValue.Ticks)
            {
                utcTicks = DateTime.MinValue.Ticks;
            }
            else if (utcTicks > DateTime.MaxValue.Ticks)
            {
                utcTicks = DateTime.MaxValue.Ticks;
            }

            return new DateTime(utcTicks, DateTimeKind.Utc);
        }
    }
}
