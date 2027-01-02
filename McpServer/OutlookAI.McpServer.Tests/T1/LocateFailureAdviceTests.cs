// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds what the AI is told when a hit of a search cannot be opened. A new search does not help with every cause: an
/// entry of the index whose folder is gone comes back in every search.
/// </summary>
public sealed class LocateFailureAdviceTests
{
    [Fact]
    public void FolderNotFound_SaysStaleIndexRow_AndDoesNotPromiseARetry()
    {
        // The index can hold mails of a shared mailbox under a folder that Outlook does not have. A search gives them,
        // and nothing can open them.
        string message = LocateFailureAdvice.Describe("url:FolderNotFound fallback:FolderNotFound");

        Assert.Contains("no longer exists in Outlook", message, StringComparison.Ordinal);
        Assert.Contains("A new search gives the same hit again", message, StringComparison.Ordinal);
        Assert.Contains("ignore this hit", message, StringComparison.Ordinal);
        Assert.Contains("url:FolderNotFound", message, StringComparison.Ordinal);
        Assert.DoesNotContain("may have moved", message, StringComparison.Ordinal);
    }

    [Fact]
    public void StoreNotFound_PointsAtTheMailboxNotTheItem()
    {
        string message = LocateFailureAdvice.Describe("url:StoreNotFound fallback:StoreNotFound");

        Assert.Contains("not open in this Outlook profile", message, StringComparison.Ordinal);
        // The argument that search takes. It refuses one called 'store'.
        Assert.Contains("storeId from list_accounts as store_id", message, StringComparison.Ordinal);
        Assert.DoesNotContain("store=", message, StringComparison.Ordinal);
    }

    [Fact]
    public void ItemGoneFromAnExistingFolder_StillRecommendsRerunning()
    {
        // Here a new search does help: the folder is there, and the mail has moved.
        string message = LocateFailureAdvice.Describe("url:NoSubjectTimeMatch fallback:NoSubjectTimeMatch");

        Assert.Contains("moved or deleted", message, StringComparison.Ordinal);
        Assert.Contains("Search again for a fresh id", message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("url:RootFolderUnavailable fallback:RootFolderUnavailable", "outlook_health")]
    [InlineData("url:FoldersNotAllRead fallback:FolderNotFound", "is not known")]
    [InlineData("url:UrlNotParsable fallback:NoItemPathDisplay", "does not say where it is")]
    [InlineData("url:COMException 0x80010001 fallback:COMException 0x80010001", "Try again in a moment")]
    public void EveryKnownTokenGetsItsOwnRemedy(string token, string expected)
    {
        Assert.Contains(expected, LocateFailureAdvice.Describe(token), StringComparison.Ordinal);
    }

    /// <summary>
    /// The second way looks in other folders than the mail's in a shared mailbox, and for a subject with a slash. That it finds
    /// none of them does not say that the mail's folder is gone.
    /// </summary>
    [Theory]
    [InlineData("url:NoSubjectTimeMatch fallback:FolderNotFound", "Search again for a fresh id")]
    [InlineData("url:COMException 0x80010001 fallback:FolderNotFound", "Try again in a moment")]
    [InlineData("url:UrlNotParsable fallback:FolderNotFound", "does not say where it is")]
    public void AFolderTheSecondWayDoesNotFind_IsNotSaidToBeGone(string error, string expected)
    {
        Assert.Contains(expected, LocateFailureAdvice.Remedy(error), StringComparison.Ordinal);
        Assert.DoesNotContain("no longer exists", LocateFailureAdvice.Remedy(error), StringComparison.Ordinal);
    }

    [Fact]
    public void UnknownOrMissingTokens_StillProduceAnActionableSentence()
    {
        foreach (string? token in new[] { null, string.Empty, "something new" })
        {
            string message = LocateFailureAdvice.Describe(token);
            Assert.Contains("could not be opened in Outlook", message, StringComparison.Ordinal);
            Assert.Contains("Search again", message, StringComparison.Ordinal);
            Assert.Contains("by hand in Outlook", message, StringComparison.Ordinal);
        }

        Assert.Contains("(unknown)", LocateFailureAdvice.Describe(null), StringComparison.Ordinal);
    }
}
