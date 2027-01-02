// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Finds which text an Outlook ConversationID is the MD5 hash of: MS-OXOMSG gives that rule for an item whose id does not
/// come from the GUID in its conversation index. The live tests of drafts print the name of the text that matched, never the
/// text.
/// </summary>
public static class ConversationIdHashes
{
    /// <summary>The encodings and letter cases tried for every text, in the order in which they are reported.</summary>
    public static readonly IReadOnlyList<string> Variants = new[] { "utf16", "utf16-upper", "utf8", "utf8-upper" };

    /// <summary>The MD5 of <paramref name="text"/> in one of <see cref="Variants"/>, as upper-case hex like Outlook's ConversationID.</summary>
    [SuppressMessage("Security", "CA5351:Do Not Use Broken Cryptographic Algorithms",
        Justification = "Not cryptography: MD5 is the derivation MS-OXOMSG specifies for a ConversationId, and this test reproduces Outlook's own value to compare with it. Nothing is protected by the hash.")]
    public static string Md5Hex(string text, string variant)
    {
        ArgumentNullException.ThrowIfNull(text);
        string cased = variant.EndsWith("-upper", StringComparison.Ordinal) ? text.ToUpperInvariant() : text;
        byte[] bytes = variant.StartsWith("utf16", StringComparison.Ordinal)
            ? Encoding.Unicode.GetBytes(cased)
            : Encoding.UTF8.GetBytes(cased);
        return Convert.ToHexString(MD5.HashData(bytes));
    }

    /// <summary>
    /// "label/variant" for every text whose hash is <paramref name="conversationId"/>, with commas between them; "none" when
    /// none matches, and "-" when there is no id to compare.
    /// </summary>
    public static string Describe(string? conversationId, params (string Label, string? Text)[] candidates)
    {
        if (string.IsNullOrEmpty(conversationId))
        {
            return "-";
        }

        List<string> matches = new List<string>();
        foreach ((string label, string? text) in candidates)
        {
            if (text == null)
            {
                continue;
            }

            foreach (string variant in Variants)
            {
                if (string.Equals(Md5Hex(text, variant), conversationId, StringComparison.OrdinalIgnoreCase))
                {
                    matches.Add(label + "/" + variant);
                }
            }
        }

        return matches.Count == 0 ? "none" : string.Join(",", matches);
    }
}
