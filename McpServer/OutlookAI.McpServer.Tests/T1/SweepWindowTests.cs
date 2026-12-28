using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How far back a search over everything reads new mail from Outlook. Each store goes by the newest mail at its own place in
/// the index, less a margin. A store without one gets the widest window, read off the wall clock: by the newest mail of the
/// profile, the one store whose window cannot be measured would get the narrowest one of all.
/// <para>
/// Driven through the real <see cref="MailService"/> against stand-ins. No mailbox and no Windows Search index are touched.
/// </para>
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class SweepWindowTests
{
    private const string IndexedStore = AliceMailbox.Store;

    private const string IndexedPrefix = AliceMailbox.StorePrefix;

    /// <summary>A data file the index catalog has never heard of - the fallback window's own case.</summary>
    private const string PstStore = "Archive Old.pst";

    private static readonly DateTime Frontier = AliceMailbox.Frontier;

    /// <summary><c>MailService.SweepSafetyMargin</c>, which is private and subtracted from every window.</summary>
    private static readonly TimeSpan SafetyMargin = TimeSpan.FromMinutes(10);

    private static readonly ComStoreDetail[] ProfileStores =
    {
        new ComStoreDetail(IndexedStore, "store-alice", 0, true),
        new ComStoreDetail(PstStore, "store-pst", 3, null),
    };

    [Fact]
    public void TheFallbackWindowHandedToOutlook_IsReadOffTheWallClock()
    {
        SweepRecorder session = new SweepRecorder();
        using MailService service = Service(session, Index());

        DateTime before = DateTime.UtcNow;
        service.Search(Unscoped());
        DateTime after = DateTime.UtcNow;

        DateTime since = Assert.Single(session.SinceArguments);
        Assert.InRange(
            since,
            before - MailService.EmptyIndexSweepWindow - SafetyMargin,
            after - MailService.EmptyIndexSweepWindow - SafetyMargin);

        // Stated as an inequality too, because the range above would also be satisfied by a
        // frontier that happened to sit inside it.
        Assert.NotEqual(Frontier - SafetyMargin, since);
    }

    [Fact]
    public void AStoreTiedToAPlaceInTheIndex_GetsItsOwnFrontierWindow_AndOneThatIsNot_NoneOfItsNamesake()
    {
        // The other side of the same statement: the store the index holds is read back from its newest mail there. A place
        // that only bears the other store's name is another store's, and its newest mail says nothing about this one.
        SearchWorld world = new();
        SearchWorld.Mailbox alice = world.DataFile(IndexedStore), archive = world.DataFile(PstStore, indexed: false);
        world.PutIndexed(alice.Holding(world, "Inbox", 3), "the newest here", SearchWorld.Noon.AddHours(-1));
        world.PutIndexed(world.OldCopy(archive, "abc1").Holding(world, "Inbox", 3), "the newest there", SearchWorld.Noon);
        using MailService service = world.Service();

        service.Search(SearchWorld.Request());

        KeyValuePair<string, DateTime> only = Assert.Single(Assert.Single(world.Swept).PerStore!);
        Assert.Equal((alice.StoreEntryId, SearchWorld.Noon.AddHours(-1) - SafetyMargin), (only.Key, only.Value));
    }

    // ======================================================================== fixtures

    private static SearchRequest Unscoped()
    {
        return new SearchRequest { Query = "test", Top = 25, SnippetChars = 0 };
    }

    private static MailService Service(SweepRecorder session, StubIndexClient index)
    {
        return new MailService(new DirectGateway(session.AsSession()), null, index);
    }

    /// <summary>The mixed profile: one store the catalog knows, one data file it does not.</summary>
    private static StubIndexClient Index() => new(new[] { IndexedPrefix }, Frontier);

    /// <summary>Records every sweep the service asks Outlook for, with the window arguments it was asked for them with.</summary>
    private sealed class SweepRecorder
    {
        private readonly List<DateTime> _since = new List<DateTime>();
        private readonly List<IReadOnlyDictionary<string, DateTime>?> _perStore =
            new List<IReadOnlyDictionary<string, DateTime>?>();

        internal IReadOnlyList<DateTime> SinceArguments => _since;

        internal IReadOnlyList<IReadOnlyDictionary<string, DateTime>?> PerStoreArguments => _perStore;

        internal IOutlookSession AsSession() => StandInSession.Create(
            ProfileStores,
            script: standIn => standIn.Answering(
                nameof(IOutlookSession.SweepFoldersNewerThan),
                // Arguments 0 and 6 are sinceUtc and perStoreSinceUtc; see IOutlookSession.SweepFoldersNewerThan.
                args => Sweep((DateTime)args![0]!, args[6] as IReadOnlyDictionary<string, DateTime>)));

        private ComSweepResult Sweep(DateTime sinceUtc, IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc)
        {
            _since.Add(sinceUtc);
            _perStore.Add(perStoreSinceUtc);

            return new ComSweepResult(
                new[] { Mail("AA1", IndexedStore, "store-alice"), Mail("BB1", PstStore, "store-pst") },
                foldersSwept: 8,
                foldersSkipped: 0,
                sweptFolders: new[] { IndexedStore + "/Inbox", PstStore + "/Inbox" },
                storesRead: new[] { "store-alice", "store-pst" });
        }

        private static ComMailBrief Mail(string entryId, string store, string storeId)
        {
            return new ComMailBrief(
                entryId: entryId,
                storeDisplayName: store,
                storeId: storeId,
                folderName: "Inbox",
                folderKind: "inbox",
                subject: "a test mail",
                senderName: "Bob",
                senderAddress: "bob@example.com",
                receivedTime: Frontier,
                isRead: true,
                hasAttachments: false,
                sizeBytes: 2048,
                body: "test body");
        }
    }
}
