// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The one place a <see cref="DateTime"/> becomes a date in a filter for Outlook (<c>@SQL=</c>) or in a query for Windows
    /// Search.
    /// <para>
    /// Outlook reads such a date by the Windows regional settings. Where the day comes first it swaps day and month of an
    /// <c>MM/dd/yyyy</c> date whose day is 12 or lower, and answers about another period without an error. A year of four digits
    /// in front cannot be a day or a month, so <c>yyyy-MM-dd</c> is read the same everywhere. The calling thread's own culture
    /// would not do: it can differ from the Windows settings Outlook reads by.
    /// </para>
    /// <para>
    /// Measured on a Windows set to Dutch, <c>Folder.GetTable</c> and <c>Items.Restrict</c> alike: <c>yyyy-MM-dd HH:mm:ss</c>
    /// gave exactly the right mails, with and without the seconds. The ISO form with a <c>T</c> between date and time does not
    /// throw either and gave nearly the whole folder, so never use it.
    /// </para>
    /// </summary>
    public static class DaslDateLiteral
    {
        /// <summary>
        /// The form of the date. Always used with <see cref="CultureInfo.InvariantCulture"/>, so that the digits and separators
        /// are these everywhere.
        /// </summary>
        public const string Format = "yyyy-MM-dd HH:mm:ss";

        /// <summary>
        /// The date, without quotes around it. Both query languages compare in UTC: a <see cref="DateTimeKind.Local"/> value is
        /// converted, and an <see cref="DateTimeKind.Unspecified"/> one is taken as UTC already.
        /// </summary>
        public static string FormatUtc(DateTime value)
        {
            DateTime utc = value.Kind == DateTimeKind.Local ? value.ToUniversalTime() : value;
            return utc.ToString(Format, CultureInfo.InvariantCulture);
        }
    }
}
