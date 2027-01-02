// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.Text
{
    /// <summary>
    /// Reads the recipients a draft tool is given: entries with a ';' or a ',' between them.
    /// <para>
    /// A comma stands inside names too, as in <c>Jansen, Piet &lt;piet@example.com&gt;</c>. Cut there, the first half is a name of its own,
    /// and Outlook looks that up in the address book, where it can be somebody else, who then gets the mail. So no recipient is
    /// guessed: a name with a comma and its address behind it is one recipient, and a list with a comma that fits neither that nor
    /// one address after another is refused with the words that say how to write it.
    /// </para>
    /// <para>
    /// <c>Sales, Piet &lt;piet@example.com&gt;</c> is one recipient too, whatever the address book holds: a group called Sales before a
    /// person is written just like a surname before a first name. A ';' keeps the two apart.
    /// </para>
    /// </summary>
    public static class RecipientList
    {
        private const string Address = @"[^\s;,<>""@]+@[^\s;,<>""@]+";

        private const string QuotedText = @"""(?:[^""\\]|\\.)*""";

        private static readonly Regex AddressAlone = new Regex("^" + Address + "$", RegexOptions.CultureInvariant);

        private static readonly Regex QuotedAlone = new Regex("^" + QuotedText + "$", RegexOptions.CultureInvariant | RegexOptions.Singleline);

        /// <summary>A name, or none, and an address in angle brackets. A part of the name may be in double quotes, or all of it.</summary>
        private static readonly Regex WithAddress = new Regex(
            "^(?<name>(?:" + QuotedText + @"|[^""<>])*)<\s*(?<address>" + Address + @")\s*>$", RegexOptions.CultureInvariant | RegexOptions.Singleline);

        /// <summary>How a recipient is written whose name holds a comma, for every text that says so.</summary>
        public const string NameWithComma = "\"Jansen, Piet\" <piet@example.com>";

        private const string HowToWrite = " Put ';' between recipients, and a name with a comma in double quotes with its address behind it, as in "
            + NameWithComma + ". Nothing was created or changed.";

        /// <summary>The recipients, each as Outlook is given it; none for an empty list.</summary>
        /// <exception cref="ArgumentException">It cannot be told where one recipient ends and the next begins. The message says how to write it.</exception>
        public static IReadOnlyList<string> Read(string? list)
        {
            List<Entry> entries = Cut(list ?? string.Empty);
            var recipients = new List<string>(entries.Count);
            for (int i = 0; i < entries.Count; i++)
            {
                Entry entry = entries[i];
                bool besideComma = entry.CommaBefore || (i + 1 < entries.Count && entries[i + 1].CommaBefore);
                if (!entry.IsBareName || !besideComma)
                {
                    recipients.Add(entry.ForOutlook());
                    continue;
                }

                // "Jansen, Piet <piet@example.com>": one name, when nothing but these two can belong to it.
                string? whole = i + 1 < entries.Count && entries[i + 1].CommaBefore ? entries[i + 1].BehindComma(entry.Text) : null;
                if (whole == null)
                {
                    string both = i + 1 < entries.Count && entries[i + 1].CommaBefore
                        ? entry.Text + ", " + entries[i + 1].Text
                        : entries[i - 1].Text + ", " + entry.Text;
                    throw Refused("It cannot be told whether the comma in '" + both + "' is part of a name or stands between two recipients.");
                }

                recipients.Add(whole);
                i++;
            }

            return recipients;
        }

        /// <summary>The list in pieces, cut at every ';' and ',' that is not inside double quotes or angle brackets.</summary>
        private static List<Entry> Cut(string list)
        {
            var entries = new List<Entry>();
            int start = 0;
            char closing = '\0';
            bool commaBefore = false;
            for (int i = 0; i <= list.Length; i++)
            {
                char c = i < list.Length ? list[i] : ';';
                if (closing != '\0')
                {
                    if (i == list.Length)
                    {
                        throw Refused("A " + (closing == '"' ? "double quote" : "'<'") + " is not closed in '" + list.Substring(start).Trim() + "'.");
                    }

                    if (c == '\\' && closing == '"' && i + 1 < list.Length)
                    {
                        i++;
                    }
                    else if (c == closing)
                    {
                        closing = '\0';
                    }
                }
                else if (c == '"' || c == '<')
                {
                    closing = c == '<' ? '>' : c;
                }
                else if (c == ';' || c == ',')
                {
                    string text = list.Substring(start, i - start).Trim();
                    if (text.Length > 0)
                    {
                        entries.Add(new Entry(text, commaBefore && entries.Count > 0));
                        commaBefore = false;
                    }

                    // Of several in a row, a ';' among them parts two recipients for certain.
                    commaBefore = c == ',' && (text.Length > 0 || commaBefore);
                    start = i + 1;
                }
            }

            return entries;
        }

        private static ArgumentException Refused(string why) => new ArgumentException(why + HowToWrite);

        /// <summary>One piece of the list.</summary>
        private sealed class Entry
        {
            private readonly Match _withAddress;

            internal Entry(string text, bool commaBefore)
            {
                Text = text;
                CommaBefore = commaBefore;
                _withAddress = WithAddress.Match(text);
                IsBareName = !_withAddress.Success && !AddressAlone.IsMatch(text) && !QuotedAlone.IsMatch(text);
            }

            internal string Text { get; }

            /// <summary>Whether a comma and no ';' stands between it and the piece before it.</summary>
            internal bool CommaBefore { get; }

            /// <summary>Whether it is neither an address, nor a name with its address, nor in double quotes, so that a comma beside it can be part of it.</summary>
            internal bool IsBareName { get; }

            /// <summary>The recipient <c>"before, name" &lt;address&gt;</c> when this is a name without quotes and its address, else null.</summary>
            internal string? BehindComma(string before)
            {
                string name = _withAddress.Groups["name"].Value.Trim();
                return _withAddress.Success && name.Length > 0 && name.IndexOf('"') < 0 && IsName(before)
                    ? "\"" + before + ", " + name + "\" <" + _withAddress.Groups["address"].Value + ">"
                    : null;
            }

            internal string ForOutlook()
            {
                if (_withAddress.Success)
                {
                    // Outlook does not resolve "piet@example.com <piet@example.com>": a name that is an address stays away.
                    string name = _withAddress.Groups["name"].Value.Trim();
                    string address = _withAddress.Groups["address"].Value;
                    string shown = name.Trim('"', '\'').Trim();
                    return shown.Length == 0 || AddressAlone.IsMatch(shown) ? address : name + " <" + address + ">";
                }

                if (QuotedAlone.IsMatch(Text))
                {
                    // All of it in quotes: one recipient, whatever is in it.
                    string inside = Regex.Replace(Text.Substring(1, Text.Length - 2), @"\\(.)", "$1").Trim();
                    Match named = WithAddress.Match(inside);
                    if (named.Success && named.Groups["name"].Value.IndexOf('"') < 0)
                    {
                        return "\"" + named.Groups["name"].Value.Trim() + "\" <" + named.Groups["address"].Value + ">";
                    }

                    return AddressAlone.IsMatch(inside) || (IsName(inside) && inside.Length > 0) ? inside : throw Unreadable();
                }

                return Text.IndexOfAny(new[] { '"', '<', '>' }) < 0 && Text.IndexOf('@') == Text.LastIndexOf('@')
                    ? Text
                    : throw Unreadable();
            }

            private ArgumentException Unreadable() => Refused("'" + Text + "' is no name, no address and no name with one address behind it.");

            private static bool IsName(string text) => text.IndexOfAny(new[] { '"', '<', '>', '@' }) < 0;
        }
    }
}
