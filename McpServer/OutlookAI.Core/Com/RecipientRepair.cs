using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>One recipient, as little of it as tells it from another.</summary>
    internal readonly struct RecipientKey
    {
        internal RecipientKey(int type, string? name, string? address)
        {
            Type = type;
            Name = name ?? string.Empty;
            Address = address ?? string.Empty;
        }

        /// <summary>1 To, 2 Cc, 3 Bcc.</summary>
        internal int Type { get; }

        /// <summary>The name shown.</summary>
        internal string Name { get; }

        /// <summary>The address as the address book gives it; empty for one Outlook could not resolve.</summary>
        internal string Address { get; }

        /// <summary>What a person would have typed to get this recipient.</summary>
        internal string Text => Address.IndexOf('@') >= 0 || Name.Length == 0 ? Address : Name;

        /// <summary>
        /// True when <paramref name="now"/> is this recipient, resolved meanwhile or not: the same address, or - for one that
        /// had none - its name as the name or the address.
        /// </summary>
        internal bool IsStill(RecipientKey now)
        {
            return Type == now.Type
                && (Address.Length > 0 && now.Address.Length > 0
                    ? Same(Address, now.Address)
                    : Same(Name, now.Name) || (Address.Length == 0 && Same(Name, now.Address)));
        }

        /// <summary>
        /// True when <paramref name="now"/> is this recipient with something typed onto it: its text inside a longer one,
        /// of which the address book knows nothing either. A name the address book has resolved meanwhile is not one.
        /// </summary>
        internal bool IsTypedOnto(RecipientKey now)
        {
            string longer = now.Text;
            return Type == now.Type
                && Text.Length > 0
                && longer.Length > Text.Length
                && longer.IndexOf(Text, StringComparison.OrdinalIgnoreCase) >= 0
                && (now.Address.Length == 0 || Text.IndexOf('@') >= 0);
        }

        private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>What has to be done to a draft's recipients to have the ones from before again.</summary>
    internal sealed class RecipientRepair
    {
        internal RecipientRepair(IReadOnlyList<int> remove, IReadOnlyList<RecipientKey> putBack)
        {
            Remove = remove;
            PutBack = putBack;
        }

        /// <summary>One-based positions to remove, last first.</summary>
        internal IReadOnlyList<int> Remove { get; }

        /// <summary>Recipients to add again, because what was removed was one of them with something typed onto it.</summary>
        internal IReadOnlyList<RecipientKey> PutBack { get; }

        /// <summary>
        /// The repair that turns <paramref name="now"/> into <paramref name="before"/>. Never removes more recipients than
        /// the list has grown by, but for one it puts back: a recipient that looks new because Outlook knows it by another
        /// name meanwhile stays. Where there are more new ones than that, those without an address go first, as typed text
        /// has none. Pure.
        /// </summary>
        internal static RecipientRepair Plan(IReadOnlyList<RecipientKey> before, IReadOnlyList<RecipientKey> now)
        {
            List<RecipientKey> missing = before.ToList();
            List<int> unknown = new List<int>();
            for (int i = 0; i < now.Count; i++)
            {
                RecipientKey one = now[i];
                int at = missing.FindIndex(b => b.IsStill(one));
                if (at >= 0)
                {
                    missing.RemoveAt(at);
                }
                else
                {
                    unknown.Add(i);
                }
            }

            List<int> remove = new List<int>();
            List<RecipientKey> putBack = new List<RecipientKey>();
            foreach (int position in unknown.ToArray())
            {
                int at = missing.FindIndex(b => b.IsTypedOnto(now[position]));
                if (at >= 0)
                {
                    remove.Add(position + 1);
                    putBack.Add(missing[at]);
                    missing.RemoveAt(at);
                    unknown.Remove(position);
                }
            }

            remove.AddRange(unknown
                .OrderBy(i => now[i].Address.Length == 0 ? 0 : 1)
                .ThenByDescending(i => i)
                .Take(Math.Max(0, now.Count - before.Count))
                .Select(i => i + 1));
            remove.Sort((a, b) => b.CompareTo(a));
            return new RecipientRepair(remove, putBack);
        }
    }
}
