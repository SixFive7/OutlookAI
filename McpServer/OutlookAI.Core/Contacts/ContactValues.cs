// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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

                    text = ContactFieldText.OfList(texts) ?? string.Empty;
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

            if (field.Kind == ContactFieldKind.Text)
            {
                text = value;
                return true;
            }

            if (!ContactFieldText.TryToOutlook(field, value.Trim(), out object taken))
            {
                problem = field.Kind == ContactFieldKind.Choice
                    ? "is one of: " + string.Join(", ", field.Choices) + "."
                    : "is a date: give yyyy-MM-dd.";
                return false;
            }

            text = ContactFieldText.Of(field, taken) ?? string.Empty;
            return true;
        }

        /// <summary>A field's text as an answer shows it: a list, true, or a text with one kind of line break.</summary>
        public static object ForAnswer(ContactField? field, string text)
        {
            switch (field?.Kind)
            {
                case ContactFieldKind.List:
                    return ContactFieldText.ToList(text).ToArray();
                case ContactFieldKind.YesNo:
                    return string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);
                default:
                    return Lines(text);
            }
        }

        /// <summary>
        /// Whether two texts of a field are the same one. Outlook ends a line its own way and adds a line break at the end of
        /// notes, which is no difference, and neither is the order of a list.
        /// </summary>
        public static bool Same(ContactField? field, string? one, string? other)
        {
            if (field?.Kind == ContactFieldKind.List)
            {
                return new HashSet<string>(ContactFieldText.ToList(one!)).SetEquals(ContactFieldText.ToList(other!));
            }

            return string.Equals(Lines(one ?? string.Empty).TrimEnd(), Lines(other ?? string.Empty).TrimEnd(), StringComparison.Ordinal);
        }

        /// <summary>
        /// What a member of a group given as text is known by: its address in angle brackets, or all of it. A new member needs an
        /// address with an @, because Outlook would look a name up and could take somebody else.
        /// </summary>
        public static string MemberKey(string member, out bool canBeAdded)
        {
            int open = member.LastIndexOf('<');
            string key = (open >= 0 && member.EndsWith(">", StringComparison.Ordinal) ? member.Substring(open + 1, member.Length - open - 2) : member).Trim();
            canBeAdded = key.IndexOf('@') > 0;
            return key;
        }

        private static string Lines(string text)
        {
            return text.Replace("\r\n", "\n").Replace('\r', '\n');
        }
    }
}
