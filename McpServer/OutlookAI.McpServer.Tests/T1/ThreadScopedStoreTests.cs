// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;
using static OutlookAI.McpServer.Tests.T1.ThreadAnswerOrRefusalTests;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>store_id</c> of <c>thread</c>: only the mailbox it names is asked about, so that no other one can refuse the
/// call, and the answer says that nothing else was read.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ThreadScopedStoreTests
{
    [Fact]
    public void TheMailboxThatWasNamed_IsAllThatIsAskedAbout_AndTheAnswerSaysSo()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        Member(world, archive, 3, indexed: false);
        LacksAMail(world, archive.Mailbox);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, alice.Mailbox.Id);

        Assert.Equal(new[] { "mail 1" }, outcome.Hits.Select(h => h.Subject));
        Assert.Equal(alice.Mailbox.IndexPrefix, IndexRows.ScopeOf(Assert.Single(world.Searched))!.TrimEnd('/'));
        Assert.Equal(new[] { Alice }, world.Counted);
        Assert.Equal(Alice, outcome.ScopeStore);
        string advice = Assert.Single(outcome.Advice!);
        Assert.StartsWith("Only '" + Alice + "' was read. ", advice, StringComparison.Ordinal);
        Assert.Contains("without store_id", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailFromAnotherMailbox_BringsWhatOutlookHasThere_AndTheAnswerNamesBoth()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        Member(world, archive, 2);
        Member(world, archive, 3);

        // What Outlook itself has of it comes along. That mailbox was not asked about, so it does not have to be
        // complete.
        LacksAMail(world, alice.Mailbox);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(Talk, asked.EntryId, archive.Mailbox.Id);

        Assert.Equal(new[] { ("mail 1", "com"), ("mail 2", "index"), ("mail 3", "index") }, outcome.Hits.Select(h => (h.Subject!, h.Source)));
        Assert.StartsWith(
            "Only '" + Archive + "' was read, and what Outlook itself has of this conversation in '" + Alice + "'.",
            Assert.Single(outcome.Advice!), StringComparison.Ordinal);
    }

    [Fact]
    public void TheMailboxThatWasNamed_StillHasToBeComplete()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out Folder archive);
        Mail asked = Member(world, alice, 1);
        LacksAMail(world, archive.Mailbox);
        using MailService service = world.Service();

        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, asked.EntryId, archive.Mailbox.Id));

        Assert.Equal(("behind", Archive), (refused.Refusal.Reason, refused.Refusal.Store));
        Assert.DoesNotContain("What also works", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailboxTheIndexDoesNotHold_IsRefused_ThoughEveryOtherOneIsComplete()
    {
        // An answer from the other mailboxes would look complete and lack this one.
        SearchWorld world = new();
        Mail asked = Member(world, world.DataFile(Alice).Holding(world, "Inbox", 3), 1);
        Mailbox archive = world.DataFile(Archive, indexed: false);
        archive.Holding(world, "Inbox", 3);
        using MailService service = world.Service();

        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(() => service.Thread(Talk, asked.EntryId, archive.Id));

        Assert.Equal(("notInTheIndex", Archive), (refused.Refusal.Reason, refused.Refusal.Store));
    }

    [Fact]
    public void AStoreIdOfNoMailboxHere_AndAName_AreErrors_AndNoOtherMailboxIsReadInstead()
    {
        SearchWorld world = TwoMailboxes(out Folder alice, out _);
        Mail asked = Member(world, alice, 1);
        using MailService service = world.Service();

        foreach (string wrong in new[] { TestFolders.StoreId("Not open here"), Alice })
        {
            Assert.Throws<ArgumentException>(() => service.Thread(Talk, asked.EntryId, wrong));
        }

        Assert.Throws<ArgumentException>(() => service.Thread(null, null, alice.Mailbox.Id));
        Assert.Empty(world.Steps);
    }
}
