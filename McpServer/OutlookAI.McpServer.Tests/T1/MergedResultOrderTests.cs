// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The newest first holds for the list that the caller gets, and not only for the question to the index: mail that the index does not
/// hold yet is put between the index's hits.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class MergedResultOrderTests
{
    /// <summary>A search of a mailbox with a mail that the index lacks, between two that it holds. It holds one without a date as well.</summary>
    private static SearchOutcome Search(int top)
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice of yesterday", Noon.AddDays(-1));
        world.PutIndexed(inbox, "invoice of noon");
        world.Index(inbox, world.Put(inbox, "invoice without a date", noTime: true));
        world.Put(inbox, "invoice of this morning", Noon.AddMinutes(-9));
        using MailService service = world.Service();
        return service.Search(Request(top: top));
    }

    [Fact]
    public void TheNewestComesFirst_AndAHitWithoutADateLast()
    {
        Assert.Equal(new[] { "invoice of noon", "invoice of this morning", "invoice of yesterday", "invoice without a date" }, Subjects(Search(25)));
    }

    [Fact]
    public void TheListIsCutAfterItWasPutInOrder()
    {
        SearchOutcome two = Search(2);

        Assert.Equal(new[] { "invoice of noon", "invoice of this morning" }, Subjects(two));
        Assert.True(two.Truncated);
        Assert.False(Search(4).Truncated);
    }
}
