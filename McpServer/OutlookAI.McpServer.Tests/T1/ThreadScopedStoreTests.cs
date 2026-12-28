using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.ConversationWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>thread</c>'s store_id: the mailbox a caller names is all that is asked about, so nothing else can refuse the call and
/// the answer says that nothing else was read. One that cannot be looked up has every mailbox asked, and then every mailbox
/// has to be complete.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ThreadScopedStoreTests
{
    [Fact]
    public void TheMailboxThatWasNamed_IsAllThatIsAskedAbout_AndTheAnswerSaysSo()
    {
        ConversationWorld world = new ConversationWorld()
            .With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false).WithNewMail(Archive);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationWorld.ConversationId, MailEntryId, TestFolders.StoreId(Alice));

        Assert.Equal(new[] { "mail 1" }, outcome.Hits.Select(h => h.Subject));
        Assert.All(world.ConversationStatements, sql => Assert.Equal(SearchCheckTests.PrefixOf(Alice), IndexRows.ScopeOf(sql)));
        Assert.Equal((Alice, null), (outcome.ScopeStore, outcome.ScopeWidened));
        string advice = Assert.Single(outcome.Advice!);
        Assert.StartsWith("Only '" + Alice + "' was read. ", advice, StringComparison.Ordinal);
        Assert.Contains("without store_id", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailFromAnotherMailbox_BringsWhatOutlookHasThere_AndTheAnswerNamesBoth()
    {
        ConversationWorld world = new ConversationWorld()
            .With(Alice, Inbox, 1).With(Archive, Inbox, 2, fromOutlook: false).With(Archive, Inbox, 3, fromOutlook: false);
        using MailService service = world.Service();

        ThreadOutcome outcome = service.Thread(ConversationWorld.ConversationId, MailEntryId, TestFolders.StoreId(Archive));

        Assert.Equal(new[] { "mail 1", "mail 2", "mail 3" }, outcome.Hits.Select(h => h.Subject));
        Assert.Equal(new[] { "com", "index", "index" }, outcome.Hits.Select(h => h.Source));
        Assert.StartsWith(
            "Only '" + Archive + "' was read, and what Outlook itself has of this conversation in '" + Alice + "'.",
            Assert.Single(outcome.Advice!), StringComparison.Ordinal);
    }

    [Fact]
    public void TheMailboxThatWasNamed_StillHasToBeComplete()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1).WithNewMail(Archive);
        using MailService service = world.Service();

        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(
            () => service.Thread(ConversationWorld.ConversationId, MailEntryId, TestFolders.StoreId(Archive)));

        Assert.Equal(("behind", Archive), (refused.Refusal.Reason, refused.Refusal.Store));
    }

    [Fact]
    public void AMailboxOutlookDoesNotHave_HasEveryMailboxAsked_AndEachHasToAnswer()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        using MailService service = world.Service();
        string unknown = TestFolders.StoreId("Not open here");

        ThreadOutcome outcome = service.Thread(ConversationWorld.ConversationId, MailEntryId, unknown);
        Assert.All(world.ConversationStatements, sql => Assert.Null(IndexRows.ScopeOf(sql)));
        Assert.Equal((true, null), (outcome.ScopeWidened, outcome.ScopeStore));
        Assert.Contains("every mailbox was read", Assert.Single(outcome.Advice!), StringComparison.Ordinal);

        world.WithNewMail(Archive);
        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(() => service.Thread(ConversationWorld.ConversationId, MailEntryId, unknown));
        Assert.Equal(("behind", Archive), (refused.Refusal.Reason, refused.Refusal.Store));
    }

    [Fact]
    public void AMailboxTheIndexDoesNotHold_IsRefused_ThoughEveryOtherOneIsComplete()
    {
        // It used to be answered from the other mailboxes, with a flag that said the lookup was widened.
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        world.InIndex.Remove(Archive);
        using MailService service = world.Service();

        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(
            () => service.Thread(ConversationWorld.ConversationId, MailEntryId, TestFolders.StoreId(Archive)));

        Assert.Equal(("notInTheIndex", Archive), (refused.Refusal.Reason, refused.Refusal.Store));
    }

    [Fact]
    public void ANameIsNoStoreId_AndNoMailAtAllIsNoQuestion()
    {
        ConversationWorld world = new ConversationWorld().With(Alice, Inbox, 1);
        using MailService service = world.Service();

        Assert.Equal("store_id", Assert.Throws<ArgumentException>(() => service.Thread(ConversationWorld.ConversationId, null, Alice)).ParamName);
        Assert.Throws<ArgumentException>(() => service.Thread(null, null, TestFolders.StoreId(Alice)));
        Assert.Empty(world.ConversationStatements);
    }
}
