// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary><c>fix_search</c> as an AI calls it: held back once, and then the same call again with the code of that answer.</summary>
internal static class RepairAsks
{
    private const string Opening =
        HeldBackException.Opening + "nothing was changed yet, because a repair of the search is the user's to decide. ";

    /// <summary>
    /// What the answer says when this call is held back: what would happen, and to ask the user first. The request has its code from
    /// then on, so the same one sent again is the repeat.
    /// </summary>
    internal static string HeldBack(MailService service, SearchFixRequest request)
    {
        string answer = Assert.Throws<HeldBackException>(() => service.FixSearch(request)).Message;
        Assert.StartsWith(Opening, answer, StringComparison.Ordinal);
        request.HeldBackCode = HeldBackAnswer.CodeIn(answer);
        return answer[Opening.Length..answer.IndexOf(" " + HeldBackException.Ending, StringComparison.Ordinal)];
    }

    /// <summary>What a repair came to that the user said yes to: the call is held back once, and sent again with its code.</summary>
    internal static SearchFixOutcome AfterTheYes(MailService service, SearchFixRequest request)
    {
        HeldBack(service, request);
        return service.FixSearch(request);
    }
}
