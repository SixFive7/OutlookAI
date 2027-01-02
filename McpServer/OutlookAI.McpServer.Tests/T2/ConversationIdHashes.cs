// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The ConversationID that Outlook makes from a topic: MS-OXOMSG gives that rule for an item whose id does not come from the GUID
/// in its conversation index.
/// </summary>
public static class ConversationIdHashes
{
    /// <summary>The MD5 of the topic in capitals, in UTF-16LE, as upper-case hex like Outlook's ConversationID.</summary>
    [SuppressMessage("Security", "CA5351:Do Not Use Broken Cryptographic Algorithms",
        Justification = "Not cryptography: MD5 is the derivation MS-OXOMSG specifies for a ConversationId, and this test reproduces Outlook's own value to compare with it. Nothing is protected by the hash.")]
    public static string OfTopic(string topic)
    {
        ArgumentNullException.ThrowIfNull(topic);
        return Convert.ToHexString(MD5.HashData(Encoding.Unicode.GetBytes(topic.ToUpperInvariant())));
    }
}
