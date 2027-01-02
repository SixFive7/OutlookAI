// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What stands for a mailbox that Outlook lists and does not open. Such a mailbox gives no id and no name, so it goes by
    /// what is the same after a restart of Outlook: its place in the list, and the error it answers with. Another mailbox that
    /// comes to that place with the same error cannot be told from it, and a yes given for the one covers the other; that is
    /// why every answer names the place it leaves out. Pure.
    /// </summary>
    public static class UnopenedMailbox
    {
        // Capitals, because the list of mailboxes left out writes its ids in capitals.
        private const string Start = "UNOPENED:";

        private const string NameStart = "a mailbox that Outlook does not open (";

        /// <summary>The id it goes by, where another mailbox has its store id: <c>UNOPENED:3:80040111</c>.</summary>
        public static string IdOf(int place, int? error)
        {
            return Start + place.ToString(CultureInfo.InvariantCulture) + ":" + unchecked((uint)(error ?? 0)).ToString("X8", CultureInfo.InvariantCulture);
        }

        /// <summary>The name it goes by.</summary>
        public static string NameOf(int place)
        {
            return NameStart + place.ToString(CultureInfo.InvariantCulture) + " in its list)";
        }

        /// <summary>Whether this is such a name.</summary>
        public static bool IsName(string? name)
        {
            return name != null && name.StartsWith(NameStart, StringComparison.Ordinal);
        }

        /// <summary>The place an id made by <see cref="IdOf"/> stands for; null for anything else.</summary>
        public static int? PlaceOf(string? id)
        {
            string[] parts = id != null && id.StartsWith(Start, StringComparison.OrdinalIgnoreCase)
                ? id.Substring(Start.Length).Split(':')
                : Array.Empty<string>();
            return parts.Length == 2
                && int.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out int place) && place > 0
                && parts[1].Length == 8 && uint.TryParse(parts[1], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _)
                    ? place
                    : (int?)null;
        }
    }
}
