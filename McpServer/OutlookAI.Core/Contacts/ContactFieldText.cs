// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The text form of a contact's fields: what Outlook gives as text, and text as what Outlook takes. Both ways in one
    /// place, so that what is read can be written again. Pure.
    /// </summary>
    public static class ContactFieldText
    {
        private const string DateFormat = "yyyy-MM-dd";

        /// <summary>What Outlook gives for a date that is not there, and takes to clear one.</summary>
        internal static readonly DateTime NoDate = new DateTime(4501, 1, 1);

        /// <summary>
        /// What Outlook gives for a field, as text; null when the field is not filled: no text or only blanks, no date, the word
        /// nobody chose, a no, or an empty list. A line in a text ends with <c>\n</c>, and none stands at the end.
        /// </summary>
        /// <exception cref="ArgumentException">Outlook gave a choice there is no word for.</exception>
        public static string? Of(ContactField field, object? value)
        {
            if (field == null)
            {
                throw new ArgumentNullException(nameof(field));
            }

            if (value == null)
            {
                return null;
            }

            switch (field.Kind)
            {
                case ContactFieldKind.Date:
                    return value is DateTime day && IsDate(day) ? day.ToString(DateFormat, CultureInfo.InvariantCulture) : null;
                case ContactFieldKind.Moment:
                    return value is DateTime moment && IsDate(moment) ? Moment(moment) : null;
                case ContactFieldKind.YesNo:
                    return value is bool yes && yes ? "true" : null;
                case ContactFieldKind.Choice:
                    int choice = Convert.ToInt32(value, CultureInfo.InvariantCulture);
                    string word = choice >= 0 && choice < field.Choices.Count
                        ? field.Choices[choice]
                        : throw new ArgumentException("There is no word for the choice " + choice.ToString(CultureInfo.InvariantCulture) + ".", nameof(value));
                    return word == field.Unchosen ? null : word;
                case ContactFieldKind.List:
                    return OfList(value is string one ? new[] { one } : (value as IEnumerable)?.OfType<string>());
                default:
                    return Filled(value as string);
            }
        }

        /// <summary>Several texts as the one text of a list; null when there are none.</summary>
        public static string? OfList(IEnumerable<string>? texts)
        {
            return Filled(string.Join(
                ContactFields.ListSeparator.ToString(), (texts ?? Array.Empty<string>()).Where(t => !string.IsNullOrWhiteSpace(t)).Select(t => t.Trim())));
        }

        /// <summary>The texts of a list.</summary>
        public static IReadOnlyList<string> ToList(string text)
        {
            return (text ?? string.Empty).Split(ContactFields.ListSeparator).Select(t => t.Trim()).Where(t => t.Length > 0).ToList();
        }

        /// <summary>
        /// The text of a field as what Outlook takes: a text, a day, the number of a choice, a yes or no, or the texts of a list.
        /// An empty text is the value that empties the field. False when the text is no value of this field.
        /// </summary>
        public static bool TryToOutlook(ContactField field, string text, out object value)
        {
            if (field == null)
            {
                throw new ArgumentNullException(nameof(field));
            }

            value = string.Empty;
            bool empty = string.IsNullOrEmpty(text);
            switch (field.Kind)
            {
                case ContactFieldKind.Text:
                    value = (text ?? string.Empty).Replace("\r\n", "\n").Replace("\n", "\r\n");
                    return true;
                case ContactFieldKind.Date:
                    DateTime day = NoDate;
                    bool isDay = empty
                        || (DateTime.TryParseExact(text, DateFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, out day) && day.Year >= 1601 && IsDate(day));
                    value = day;
                    return isDay;
                case ContactFieldKind.YesNo:
                    bool yes = string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);
                    value = yes;
                    return yes || empty || string.Equals(text, "false", StringComparison.OrdinalIgnoreCase);
                case ContactFieldKind.Choice:
                    string? word = empty ? field.Unchosen : text;
                    int choice = field.Choices.ToList().FindIndex(c => string.Equals(c, word, StringComparison.OrdinalIgnoreCase));
                    value = choice;
                    return choice >= 0;
                case ContactFieldKind.List:
                    value = ToList(text!).ToArray();
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>A moment in UTC, as ISO 8601.</summary>
        private static string Moment(DateTime utc)
        {
            return utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// The value of a field a person or a program added, which can be of any kind; null when it is not filled. A moment is
        /// as Outlook shows it, in the PC's own time.
        /// </summary>
        public static string? OfOwn(object? value)
        {
            switch (value)
            {
                case string text:
                    return Filled(text);
                case bool yes:
                    return yes ? "true" : null;
                case DateTime moment:
                    return !IsDate(moment) ? null
                        : moment.ToString(moment.TimeOfDay == TimeSpan.Zero ? DateFormat : "yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);
                case IFormattable number:
                    return number.ToString(null, CultureInfo.InvariantCulture);
                case IEnumerable several:
                    return OfList(several.Cast<object?>().Select(OfOwn).OfType<string>());
                default:
                    return null;
            }
        }

        /// <summary>Whether a date Outlook gives is one.</summary>
        internal static bool IsDate(DateTime value) => value.Year < NoDate.Year - 1;

        private static string? Filled(string? text)
        {
            return string.IsNullOrWhiteSpace(text) ? null : text!.Replace("\r\n", "\n").TrimEnd('\r', '\n');
        }
    }
}
