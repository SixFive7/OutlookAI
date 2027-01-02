// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>An answer that holds a call back once, as an agent reads it: the warning, and the code at its end.</summary>
internal static class HeldBackAnswer
{
    /// <summary>Whether this is one. Its opening alone does not say so: the user's writing rules come with it too, and without a code.</summary>
    internal static bool Is(string answer)
    {
        return answer.StartsWith(HeldBackException.Opening, StringComparison.Ordinal) && answer.Contains(HeldBackException.Ending, StringComparison.Ordinal);
    }

    /// <summary>The code to send the same call again with.</summary>
    internal static string CodeIn(string answer)
    {
        Assert.StartsWith(HeldBackException.Opening, answer, StringComparison.Ordinal);
        int ending = answer.IndexOf(HeldBackException.Ending, StringComparison.Ordinal);
        Assert.True(ending > 0, "the answer gives no code to go on with");
        string code = answer[(ending + HeldBackException.Ending.Length)..];
        Assert.Matches("^[0-9a-f]{32}$", code);
        return code;
    }
}
