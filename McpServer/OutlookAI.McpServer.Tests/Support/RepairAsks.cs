// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary><c>fix_search</c> as an agent calls it (question 260): held back once, and then the same call again.</summary>
internal static class RepairAsks
{
    private const string Opening =
        HeldBackException.Opening + "nothing was changed yet, because a repair of the search is the user's to decide. ";

    private const string Ending = " If you meant it, send exactly the same call again and it will go through.";

    /// <summary>What the answer says when this call is held back: what would happen, and to ask the user first.</summary>
    internal static string HeldBack(MailService service, SearchFixRequest request)
    {
        string answer = Assert.Throws<HeldBackException>(() => service.FixSearch(request)).Message;
        Assert.StartsWith(Opening, answer, StringComparison.Ordinal);
        Assert.EndsWith(Ending, answer, StringComparison.Ordinal);
        return answer[Opening.Length..^Ending.Length];
    }

    /// <summary>What a repair came to that the user said yes to: the call is held back once, and sent again.</summary>
    internal static SearchFixOutcome AfterTheYes(MailService service, SearchFixRequest request)
    {
        HeldBack(service, request);
        return service.FixSearch(request);
    }
}
