using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.Contacts
{
    /// <summary>
    /// The values of a contact's fields in their two forms: what an assistant gives and gets (a text, a list or yes/no), and the
    /// one text of <see cref="ContactFields"/> everything else works with. Pure.
    /// </summary>
    internal static class ContactValues
    {
        /// <summary>
        /// A value an assistant gave, as the field's text; empty empties the field. False with <paramref name="problem"/>, a
        /// sentence that can follow the field's name, when it is not a value this field can have.
        /// </summary>
        public static bool TryRead(ContactField field, object? given, out string text, out string problem)
        {
            text = string.Empty;
            problem = string.Empty;
            if (given == null)
            {
                problem = "is null: leave a field out to keep it, or give \"\" to empty it.";
                return false;
            }

            if (given is string empty && empty.Length == 0)
            {
                return true;
            }

            switch (field.Kind)
            {
                case ContactFieldKind.List:
                    if (given is not IEnumerable<string?> items)
                    {
                        problem = "is a list: give [\"...\", \"...\"], the whole list as it has to be.";
                        return false;
                    }

                    List<string> texts = items.Select(item => (item ?? string.Empty).Trim()).ToList();
                    if (texts.Any(item => item.Length == 0 || item.IndexOf(ContactFields.ListSeparator) >= 0))
                    {
                        problem = "holds an empty text or a line break.";
                        return false;
                    }

                    text = string.Join(ContactFields.ListSeparator.ToString(), texts);
                    return true;

                case ContactFieldKind.YesNo:
                    if (given is not bool && !(given is string word && bool.TryParse(word, out _)))
                    {
                        problem = "is yes or no: give true or false.";
                        return false;
                    }

                    text = Convert.ToBoolean(given, CultureInfo.InvariantCulture) ? "true" : string.Empty;
                    return true;
            }

            if (given is not string value)
            {
                problem = "is a text: give it in quotes.";
                return false;
            }

            if (field.Kind == ContactFieldKind.Choice)
            {
                string? choice = field.Choices.FirstOrDefault(c => string.Equals(c, value.Trim(), StringComparison.OrdinalIgnoreCase));
                if (choice == null)
                {
                    problem = "is one of: " + string.Join(", ", field.Choices) + ".";
                    return false;
                }

                text = choice == field.Unchosen ? string.Empty : choice;
                return true;
            }

            // Outlook's own "no date" is in 4501, and its dates begin in 1601.
            if (field.Kind == ContactFieldKind.Date
                && (!DateTime.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime day)
                    || day.Year < 1601 || day.Year > 4500))
            {
                problem = "is a date: give yyyy-MM-dd.";
                return false;
            }

            text = value;
            return true;
        }

        /// <summary>A field's text as an answer shows it: a list, true, or a text with one kind of line break.</summary>
        public static object ForAnswer(ContactField? field, string text)
        {
            switch (field?.Kind)
            {
                case ContactFieldKind.List:
                    return text.Split(ContactFields.ListSeparator);
                case ContactFieldKind.YesNo:
                    return string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);
                default:
                    return Lines(text);
            }
        }

        /// <summary>
        /// Whether two texts of a field are the same one. Outlook ends a line its own way and adds a line break at the end of
        /// notes, which is no difference.
        /// </summary>
        public static bool Same(string? one, string? other)
        {
            return string.Equals(Lines(one ?? string.Empty).TrimEnd(), Lines(other ?? string.Empty).TrimEnd(), StringComparison.Ordinal);
        }

        private static string Lines(string text)
        {
            return text.Replace("\r\n", "\n").Replace('\r', '\n');
        }
    }
}
