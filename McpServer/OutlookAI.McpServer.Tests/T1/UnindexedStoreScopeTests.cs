// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A mailbox that Outlook has and the index does not: a data file, a fresh installation, a PC where indexing is off or
/// kept from it by a policy. Every search that covers it is refused, with what is wrong and what repairs it: an answer
/// without its mail would look complete. A store ID that Outlook does not know is an error of its own, and never makes
/// the search one over other mailboxes.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class UnindexedStoreScopeTests
{
    private const string Alice = "alice@example.com", Archive = "Archive Old.pst";

    private static SearchWorld WithAnArchiveTheIndexDoesNotHold(out Folder inbox, out Folder archive)
    {
        SearchWorld world = OneDataFile(out inbox);
        world.PutIndexed(inbox, "invoice of alice", Noon.AddDays(-2));
        archive = world.DataFile(Archive, indexed: false).Holding(world, "Inbox", 3);
        return world;
    }

    [Theory]
    [InlineData("every mailbox")]
    [InlineData("that mailbox")]
    [InlineData("a folder of it")]
    [InlineData("old mail alone")]
    [InlineData("new mail cannot be read")]
    public void EverySearchThatCoversIt_IsRefused_AndNamesIt(string what)
    {
        SearchWorld world = WithAnArchiveTheIndexDoesNotHold(out _, out Folder archive);
        SearchRequest request = Request(what == "that mailbox" ? archive.Mailbox.Id : null, what == "a folder of it" ? archive.Id : null);
        request.BeforeUtc = what == "old mail alone" ? Noon.AddDays(-90) : null;
        world.Before = (step, _) =>
        {
            if (step == "sweep" && what == "new mail cannot be read")
            {
                throw new TimeoutException("Outlook took too long.");
            }
        };
        using MailService service = world.Service();

        SearchRefusal refusal = Refused(service, request).Refusal;

        Assert.Equal(("notInTheIndex", Archive, archive.Mailbox.Id), (refusal.Reason, refusal.Store, refusal.StoreId));
        Assert.Null(refusal.AlsoNotComplete);

        // The index is not asked either: it could only answer with another mailbox's mail.
        Assert.Empty(world.Searched);
    }

    [Fact]
    public void TheMailboxBesideIt_AnswersByItself()
    {
        SearchWorld world = WithAnArchiveTheIndexDoesNotHold(out Folder inbox, out _);
        using MailService service = world.Service();

        SearchOutcome outcome = service.Search(Request(inbox.Mailbox.Id));

        Assert.Equal(new[] { ("invoice of alice", Alice, "index") }, outcome.Hits.Select(h => (h.Subject!, h.Store!, h.Source)));
        Assert.Null(outcome.Advice);
        Assert.Null(outcome.NotSearched);
    }

    [Fact]
    public void AStoreTheProfileDoesNotHave_IsAnError_ThatNamesTheStoresOutlookHas_AsListFoldersDoes()
    {
        // search and list_folders find a mailbox by one and the same rule.
        SearchWorld world = WithAnArchiveTheIndexDoesNotHold(out _, out _);
        using MailService service = world.Service();
        string unknown = TestFolders.StoreId("no-such-store-xyz");

        ArgumentException error = Assert.Throws<ArgumentException>(() => service.Search(Request(unknown)));

        Assert.Contains("No store in this Outlook profile has the ID", error.Message, StringComparison.Ordinal);
        Assert.Contains(Alice, error.Message, StringComparison.Ordinal);
        Assert.Contains(Archive, error.Message, StringComparison.Ordinal);
        Assert.Equal(Assert.Throws<ArgumentException>(() => service.ListFolders(unknown)).Message, error.Message);
        Assert.Empty(world.Steps);
    }
}
