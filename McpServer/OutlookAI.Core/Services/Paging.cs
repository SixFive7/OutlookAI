// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The paging the tools share: the order is stable, a page begins where the one before it ended, and an answer says
    /// so when there is more.
    /// <para>
    /// <see cref="PageWindow"/> is a window over an order that is known whole when the page is cut, as for
    /// <c>list_folders</c> and the body of <c>read</c>.
    /// </para>
    /// <para>
    /// A token (<see cref="IssueToken"/>, <see cref="ResolveToken"/>) holds the position and the
    /// <see cref="PagingFingerprint"/> of the arguments, with a checksum. The server keeps nothing, so any server
    /// process can go on with it, also after a restart, and a token used with other arguments is refused by the names
    /// of those. <c>audit_log</c> pages by it.
    /// </para>
    /// </summary>
    public static class Paging
    {
        /// <summary>What every token this helper issues starts with.</summary>
        public const string TokenPrefix = "pg1.";

        private const char PartSeparator = '\u001e';
        private const char ValueSeparator = '\u001f';

        /// <summary>
        /// A token for the page after this one. It holds <paramref name="kind"/> (the tool), a hash of each argument in
        /// <paramref name="fingerprint"/>, so that no argument's value stands in it, and <paramref name="position"/>,
        /// which only the tool that issued it understands. Base64url with a checksum, so a damaged token is told apart
        /// from one for other arguments.
        /// </summary>
        public static string IssueToken(string kind, string fingerprint, IReadOnlyList<string> position)
        {
            if (string.IsNullOrEmpty(kind) || kind.IndexOf(PartSeparator) >= 0 || kind.IndexOf(ValueSeparator) >= 0)
            {
                throw new ArgumentException("A token kind must be a plain, non-empty name.", nameof(kind));
            }

            if (position == null)
            {
                throw new ArgumentNullException(nameof(position));
            }

            foreach (string value in position)
            {
                if (value == null || value.IndexOf(PartSeparator) >= 0 || value.IndexOf(ValueSeparator) >= 0)
                {
                    throw new ArgumentException("Position values must be non-null and free of separators.", nameof(position));
                }
            }

            string payload = kind + PartSeparator + PagingFingerprint.Compact(fingerprint ?? string.Empty)
                + PartSeparator + string.Join(ValueSeparator.ToString(), position);
            return TokenPrefix + ToBase64Url(Encoding.UTF8.GetBytes(payload)) + "." + Checksum(payload);
        }

        /// <summary>
        /// Reads a token of <see cref="IssueToken"/>. <see cref="PageTokenDecision.Valid"/> gives the position, and
        /// <see cref="PageTokenDecision.RequestChanged"/> the names of the arguments that differ from those the token
        /// was issued for; the other two say that it is no token of this kind. Using a token does not use it up: it
        /// gives the same page again while the data is the same.
        /// </summary>
        public static PageTokenDecision ResolveToken(
            string? token,
            string kind,
            string fingerprint,
            out IReadOnlyList<string> position,
            out IReadOnlyList<string> changedArguments)
        {
            position = Array.Empty<string>();
            changedArguments = Array.Empty<string>();
            if (token == null || !token.StartsWith(TokenPrefix, StringComparison.Ordinal))
            {
                return PageTokenDecision.Malformed;
            }

            int dot = token.LastIndexOf('.');
            if (dot <= TokenPrefix.Length - 1)
            {
                return PageTokenDecision.Malformed;
            }

            string payload;
            try
            {
                payload = new UTF8Encoding(false, true).GetString(
                    FromBase64Url(token.Substring(TokenPrefix.Length, dot - TokenPrefix.Length)));
            }
            catch (FormatException)
            {
                return PageTokenDecision.Malformed;
            }
            catch (ArgumentException)
            {
                return PageTokenDecision.Malformed;
            }

            if (!string.Equals(Checksum(payload), token.Substring(dot + 1), StringComparison.Ordinal))
            {
                return PageTokenDecision.Malformed;
            }

            string[] parts = payload.Split(PartSeparator);
            if (parts.Length != 3)
            {
                return PageTokenDecision.Malformed;
            }

            if (!string.Equals(parts[0], kind, StringComparison.Ordinal))
            {
                return PageTokenDecision.OtherKind;
            }

            string current = PagingFingerprint.Compact(fingerprint ?? string.Empty);
            if (!string.Equals(parts[1], current, StringComparison.Ordinal))
            {
                changedArguments = PagingFingerprint.DifferingArguments(parts[1], current);
                return PageTokenDecision.RequestChanged;
            }

            position = parts[2].Length == 0 ? Array.Empty<string>() : parts[2].Split(ValueSeparator);
            return PageTokenDecision.Valid;
        }

        /// <summary>The first eight hex digits of the SHA-256 of <paramref name="text"/>'s UTF-8.</summary>
        internal static string ShortHash(string text)
        {
            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(text ?? string.Empty)).Substring(0, 8);
        }

        private static string Checksum(string payload)
        {
            return ShortHash("pg1|" + payload);
        }

        private static string ToBase64Url(byte[] bytes)
        {
            return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        }

        private static byte[] FromBase64Url(string text)
        {
            string standard = text.Replace('-', '+').Replace('_', '/');
            switch (standard.Length % 4)
            {
                case 2:
                    standard += "==";
                    break;
                case 3:
                    standard += "=";
                    break;
                case 1:
                    throw new FormatException("Not base64url.");
            }

            return Convert.FromBase64String(standard);
        }
    }

    /// <summary>What <see cref="Paging.ResolveToken"/> made of a token.</summary>
    public enum PageTokenDecision
    {
        /// <summary>A token of this kind for these arguments; its position is usable.</summary>
        Valid,

        /// <summary>Not a token this helper issued, or one that was damaged on the way.</summary>
        Malformed,

        /// <summary>A sound token, but another tool's.</summary>
        OtherKind,

        /// <summary>A token of this kind, issued for different arguments.</summary>
        RequestChanged,
    }

    /// <summary>
    /// One window of an order that is known whole when the page is cut: the items (or characters) from
    /// <see cref="Start"/> up to <see cref="End"/>, of <see cref="Total"/>. An offset outside the order is taken to its
    /// nearest end, and a negative size as 0.
    /// </summary>
    public readonly struct PageWindow
    {
        private PageWindow(int start, int count, int total)
        {
            Start = start;
            Count = count;
            Total = total;
        }

        /// <summary>Index of the first item in the window.</summary>
        public int Start { get; }

        /// <summary>How many items the window holds.</summary>
        public int Count { get; }

        /// <summary>How many items the whole order holds.</summary>
        public int Total { get; }

        /// <summary>Index just past the window.</summary>
        public int End => Start + Count;

        /// <summary>Whether items exist beyond the window - the explicit "more" signal.</summary>
        public bool HasMore => End < Total;

        /// <summary>The offset that continues the order, or null when the window reaches its end.</summary>
        public int? NextOffset => HasMore ? End : (int?)null;

        /// <summary>The window of at most <paramref name="size"/> items at <paramref name="offset"/> in an order of <paramref name="total"/>.</summary>
        public static PageWindow Of(int total, int offset, int size)
        {
            if (total < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(total), "total must not be negative.");
            }

            int start = offset < 0 ? 0 : (offset > total ? total : offset);
            int count = size <= 0 ? 0 : Math.Min(size, total - start);
            return new PageWindow(start, count, total);
        }
    }

    /// <summary>
    /// The canonical text of everything that decides which results a paged answer gives, one line per argument in a
    /// fixed order: <c>label=0</c> for one that was not given and <c>label=1|value</c> for one that was, so that one
    /// left out and an empty one differ. An argument that only shapes a page, as its size does, is not in it: a caller
    /// may change that on the way.
    /// </summary>
    public sealed class PagingFingerprint
    {
        private readonly StringBuilder _canonical = new StringBuilder(256);

        /// <summary>One argument: absent when <paramref name="value"/> is null.</summary>
        public PagingFingerprint Add(string label, string? value)
        {
            _canonical.Append(label).Append('=');
            if (value == null)
            {
                _canonical.Append('0');
            }
            else
            {
                _canonical.Append('1').Append('|').Append(value);
            }

            _canonical.Append('\n');
            return this;
        }

        /// <summary>A list argument: absent when null; otherwise its count and its values in order.</summary>
        public PagingFingerprint AddList(string label, IReadOnlyList<string>? values)
        {
            if (values == null)
            {
                _canonical.Append(label).Append("=0").Append('\n');
                return this;
            }

            _canonical.Append(label).Append("=1|").Append(values.Count.ToString(CultureInfo.InvariantCulture));
            for (int i = 0; i < values.Count; i++)
            {
                _canonical.Append('|').Append(values[i] ?? string.Empty);
            }

            _canonical.Append('\n');
            return this;
        }

        /// <summary>The canonical text.</summary>
        public override string ToString()
        {
            return _canonical.ToString();
        }

        /// <summary>
        /// The same lines with a short hash in the place of each value, so that a token that leaves the server holds no
        /// argument's value. <see cref="DifferingArguments"/> reads them too.
        /// </summary>
        public static string Compact(string canonical)
        {
            string[] lines = (canonical ?? string.Empty).Split('\n');
            StringBuilder compact = new StringBuilder(canonical?.Length ?? 0);
            foreach (string line in lines)
            {
                if (line.Length == 0)
                {
                    continue;
                }

                int equals = line.IndexOf('=');
                if (equals > 0 && line.Length > equals + 2 && line[equals + 1] == '1' && line[equals + 2] == '|')
                {
                    compact.Append(line, 0, equals + 3).Append(Paging.ShortHash(line.Substring(equals + 3)));
                }
                else
                {
                    compact.Append(line);
                }

                compact.Append('\n');
            }

            return compact.ToString();
        }

        /// <summary>
        /// The labels of the arguments in which two fingerprints differ, in their order, so that a refusal can name
        /// them. Empty when they are the same.
        /// </summary>
        public static IReadOnlyList<string> DifferingArguments(string expected, string actual)
        {
            string[] left = (expected ?? string.Empty).Split('\n');
            string[] right = (actual ?? string.Empty).Split('\n');
            List<string> changed = new List<string>();
            int max = left.Length > right.Length ? left.Length : right.Length;
            for (int i = 0; i < max; i++)
            {
                string a = i < left.Length ? left[i] : string.Empty;
                string b = i < right.Length ? right[i] : string.Empty;
                if (string.Equals(a, b, StringComparison.Ordinal))
                {
                    continue;
                }

                string label = LabelOf(a.Length > 0 ? a : b);
                if (label.Length > 0 && !changed.Contains(label))
                {
                    changed.Add(label);
                }
            }

            return changed;
        }

        private static string LabelOf(string canonicalLine)
        {
            int equals = canonicalLine.IndexOf('=');
            return equals > 0 ? canonicalLine.Substring(0, equals) : string.Empty;
        }
    }
}
