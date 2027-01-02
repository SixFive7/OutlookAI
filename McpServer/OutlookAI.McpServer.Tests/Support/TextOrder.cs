// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>What stands in a text before what, for the tests that hold an order.</summary>
internal static class TextOrder
{
    /// <summary>
    /// Fails unless every part stands in the text and the first place of each comes after that of the part before it. A part that
    /// is missing fails it too: a comparison of two places alone would take it for the first.
    /// </summary>
    public static void Holds(string text, params string[] parts)
    {
        int before = -1;
        foreach (string part in parts)
        {
            int at = text.IndexOf(part, StringComparison.Ordinal);
            Assert.True(at >= 0, "missing: " + part);
            Assert.True(at > before, "stands too early: " + part);
            before = at;
        }
    }
}
