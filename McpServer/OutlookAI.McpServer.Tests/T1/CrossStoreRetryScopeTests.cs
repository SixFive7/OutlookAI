// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When a bare EntryID does not open, the service looks in the other stores, and only then.
/// <para>
/// A failure after the item was opened is an answer about that item, and no other store can change it. Asking again
/// can repeat the work: <c>open_in_outlook</c> puts a window on the user's screen and can mark the mail read,
/// <c>save_attachment</c> writes a file and a reply leaves a draft, once per store.
/// </para>
/// <para>
/// Both halves are held here, for every call that looks for an item. The second one depends on the token "ItemNotFound",
/// which the COM layer sets where an item does not open and nowhere else: without it no other store would ever be tried.
/// </para>
/// <para>
/// The session is a stand-in that writes down in which store it was asked, and answers as it is told.
/// </para>
/// </summary>
public sealed class CrossStoreRetryScopeTests
{
    private const string NotHere = ComErrorTokens.ItemNotFound;
    private const string Refused = "COMException 0x80040111";

    /// <summary>The stand-in's answers that are no error: the item, and a call that throws.</summary>
    private const string Opened = "(opened)";
    private const string Throws = "(throws)";

    private const string Work = "store-work";
    private const string Archive = "store-archive";
    private const string Delegate = "store-delegate";

    /// <summary>The store a mail says it is in, which is no store of the list.</summary>
    private const string OwnStore = "store-of-the-mail";

    /// <summary>The draft that was saved before a reply failed.</summary>
    private const string SavedDraft = "EF00AB01";

    /// <summary>Three stores, so "stopped at the first" and "tried them all" cannot be confused.</summary>
    private static readonly ComStoreDetail[] Stores =
    {
        new ComStoreDetail("Work", Work, 0, true),
        new ComStoreDetail("Archive.pst", Archive, 3, null),
        new ComStoreDetail("Delegate", Delegate, 1, true),
    };

    /// <summary>A plausible bare EntryID: hex, even length, and long enough to be accepted as one.</summary>
    private static readonly string BareEntryId = new string('A', 140);

    /// <summary>Everything that looks for an item by its EntryID: what it asks of Outlook, and a call that does.</summary>
    private static readonly Dictionary<string, (string Operation, Action<MailService> Call)> Callers = new(StringComparer.Ordinal)
    {
        ["read"] = (nameof(IOutlookSession.TryReadItem), s => s.Read(BareEntryId)),

        // save_attachment takes only a folder inside the download folder. This one is never made: the COM session makes it,
        // and that is a stand-in here.
        ["save_attachment"] = (nameof(IOutlookSession.TrySaveAttachment), s => s.SaveAttachment(BareEntryId, 1, "never-written")),
        ["open_in_outlook"] = (nameof(IOutlookSession.TryDisplayItem), s => s.OpenInOutlook(BareEntryId)),
        ["read_contacts"] = (nameof(IOutlookSession.TryReadContact), s => s.ReadContacts(new[] { BareEntryId })),
        ["archive_mail"] = (nameof(IOutlookSession.TryGetMailInfo), s => s.ArchiveMail(new[] { BareEntryId })),
        ["move_mail"] = (nameof(IOutlookSession.TryMoveItemToFolder), s => s.MoveMail(
            new[] { BareEntryId }, OutlookIds.FolderIdFromEntryId(TestFolders.FolderEntryId("Work", "Projects")))),
        ["send"] = (nameof(IOutlookSession.TryGetSendableDraftState), s => s.Send(BareEntryId)),
        ["reply_draft"] = (nameof(IOutlookSession.TryCreateDerivedDraft), s => s.ReplyDraft(BareEntryId, "Thanks.")),
        ["update_draft"] = (nameof(IOutlookSession.TryUpdateDraft), s => s.UpdateDraft(BareEntryId, body: "New text.")),
        ["update_draft, reading first"] = (nameof(IOutlookSession.TryGetMailInfo), s => s.UpdateDraft(BareEntryId, subject: "New title")),
        ["discard_draft"] = (nameof(IOutlookSession.TryDiscardDraft), s =>
        {
            s.DraftRegistry.Register(BareEntryId);
            s.DiscardDraft(BareEntryId);
        }),
    };

    public static TheoryData<string> AllCallers() => new(Callers.Keys);

    [Theory]
    [MemberData(nameof(AllCallers))]
    public void AFailureThatIsNotAMissingItem_StopsAtTheFirstStore(string caller)
    {
        // Any other token means that a store opened the item and then refused. The other stores cannot improve on that. A
        // failure without a reason does not say that the item is elsewhere.
        foreach (string? reason in new[] { Refused, "AlreadySent", "NotInDraftsFolder", "NoInspector", null })
        {
            Assert.Equal(new string?[] { null }, AskedIn(caller, Stores, reason));
        }
    }

    [Theory]
    [MemberData(nameof(AllCallers))]
    public void AnItemThatIsNowhere_IsLookedForInEveryStore(string caller)
    {
        // If the token did not arrive, the loop would stand there and never run, and an item in another store would
        // be answered with a bare COM code.
        Assert.Equal(new[] { null, Work, Archive, Delegate }, AskedIn(caller, Stores, NotHere, NotHere, NotHere, NotHere));
    }

    [Theory]
    [MemberData(nameof(AllCallers))]
    public void TheStoreThatOpensTheItem_IsTheLastOneAsked(string caller)
    {
        Assert.Equal(new string?[] { null }, AskedIn(caller, Stores, Opened));
        Assert.Equal(new[] { null, Work, Archive }, AskedIn(caller, Stores, NotHere, NotHere, Opened));

        // Also when it then refuses, or the call fails: what it did by then would be done again in the next store.
        Assert.Equal(new[] { null, Work, Archive }, AskedIn(caller, Stores, NotHere, NotHere, Refused));
        Assert.Equal(new[] { null, Work }, AskedIn(caller, Stores, NotHere, Throws));
    }

    [Theory]
    [MemberData(nameof(AllCallers))]
    public void WithoutAnyStoreToLookIn_ItIsAskedForOnce(string caller)
    {
        Assert.Equal(new string?[] { null }, AskedIn(caller, Array.Empty<ComStoreDetail>(), NotHere));
    }

    [Fact]
    public void AKnownStore_IsNeverSecondGuessed()
    {
        // The reading before the change says where the draft is. That it is not there is then an answer.
        ScriptedSession read = new(Stores, nameof(IOutlookSession.TryUpdateDraft), NotHere);
        read.Answer(nameof(IOutlookSession.TryGetMailInfo), Opened);
        Run(read, "update_draft, reading first");
        Assert.Equal(new[] { OwnStore }, read.AskedIn(nameof(IOutlookSession.TryUpdateDraft)));

        // The store that answered counts for more than the one the draft names.
        ScriptedSession found = new(Stores, nameof(IOutlookSession.TryUpdateDraft), NotHere);
        found.Answer(nameof(IOutlookSession.TryGetMailInfo), NotHere, NotHere, Opened);
        Run(found, "update_draft, reading first");
        Assert.Equal(new[] { Archive }, found.AskedIn(nameof(IOutlookSession.TryUpdateDraft)));
    }

    [Fact]
    public void TheAnswer_IsThatOfTheStoreThatOpenedTheItem()
    {
        using MailService service = ServiceOver(new ScriptedSession(
            Stores, nameof(IOutlookSession.TrySaveAttachment), NotHere, NotHere, Opened));
        SaveAttachmentOutcome saved = service.SaveAttachment(BareEntryId, 1, "never-written");
        Assert.Equal((@"C:\saved\" + Archive + ".pdf", 3L), (saved.SavedPath, saved.SizeBytes));

        // The reason is the last store's too, and not that of the ones before it, which did not have the item.
        string? error = Run(new ScriptedSession(Stores, nameof(IOutlookSession.TryReadItem), NotHere, NotHere, Refused), "read")?.Message;
        Assert.Contains("(Outlook: " + Refused + ")", error, StringComparison.Ordinal);
    }

    [Fact]
    public void ADraftSavedBeforeAReplyFailed_IsRegistered_WhicheverStoreMadeIt()
    {
        // discard_draft takes only a registered draft, and the caller is told of this one.
        foreach (string?[] answers in new[] { new string?[] { Refused }, new string?[] { NotHere, NotHere, Refused } })
        {
            ScriptedSession session = new(Stores, nameof(IOutlookSession.TryCreateDerivedDraft), answers);
            using MailService service = ServiceOver(session);
            Assert.ThrowsAny<Exception>(() => service.ReplyDraft(BareEntryId, "Thanks."));
            Assert.True(service.DraftRegistry.Contains(SavedDraft));
        }
    }

    /// <summary>The stores in which the item was asked for, in order; null for a call without one.</summary>
    private static IReadOnlyList<string?> AskedIn(string caller, IReadOnlyList<ComStoreDetail> stores, params string?[] answers)
    {
        string operation = Callers[caller].Operation;
        ScriptedSession session = new(stores, operation, answers);
        Run(session, caller);
        return session.AskedIn(operation);
    }

    /// <summary>Makes the call and gives the error it ended in. Most end in one here; where the item was looked for is what counts.</summary>
    private static Exception? Run(ScriptedSession session, string caller)
    {
        using MailService service = ServiceOver(session);
        return Record.Exception(() => Callers[caller].Call(service));
    }

    private static MailService ServiceOver(ScriptedSession session) => new(new DirectGateway(session.AsSession));

    /// <summary>
    /// A session that is told what each call of an operation answers: an error, <see cref="Opened"/> or <see cref="Throws"/>.
    /// It writes down the store of every call, and everything else finds nothing.
    /// </summary>
    private sealed class ScriptedSession
    {
        private readonly IReadOnlyList<ComStoreDetail> _stores;
        private readonly Dictionary<string, string?[]> _answers = new(StringComparer.Ordinal);
        private readonly Dictionary<string, List<string?>> _asked = new(StringComparer.Ordinal);

        internal ScriptedSession(IReadOnlyList<ComStoreDetail> stores, string operation, params string?[] answers)
        {
            _stores = stores;
            Answer(operation, answers);
            AsSession = ForwardingSession.Create(Handle, defaultsForTheRest: true);
        }

        internal IOutlookSession AsSession { get; }

        internal void Answer(string operation, params string?[] answers) => _answers[operation] = answers;

        internal IReadOnlyList<string?> AskedIn(string operation) =>
            _asked.TryGetValue(operation, out List<string?>? asked) ? asked : new List<string?>();

        private object? Handle(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return _stores;
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
            }

            if (!_answers.TryGetValue(method.Name, out string?[]? answers))
            {
                return null;
            }

            string? store = (string?)ProxyArgs.Of(
                method, args, method.Name == nameof(IOutlookSession.TryCreateDerivedDraft) ? "sourceStoreId" : "storeId");
            if (!_asked.TryGetValue(method.Name, out List<string?>? asked))
            {
                _asked[method.Name] = asked = new List<string?>();
            }

            asked.Add(store);
            string? answer = answers[Math.Min(asked.Count, answers.Length) - 1];
            if (answer == Throws)
            {
                throw new InvalidOperationException("The call failed (T1 stand-in).");
            }

            if (answer != Opened)
            {
                ProxyArgs.SetOut(method, args, "error", answer);
                ProxyArgs.SetOut(method, args, "savedDraftEntryId", answer == NotHere ? null : SavedDraft);
                return null;
            }

            ProxyArgs.SetOut(method, args, "sizeBytes", (long)asked.Count);
            return ItemFrom(method.Name, store);
        }

        private static object ItemFrom(string operation, string? store)
        {
            ComDraftInfo mail = new(
                BareEntryId, "Work", OwnStore, "Drafts", "folder-drafts", "A subject", "someone@example.com", "01CA", "conv-1",
                Array.Empty<ComRecipientInfo>(), "A subject");
            return operation switch
            {
                nameof(IOutlookSession.TryReadItem) => new ComItemDetail(
                    BareEntryId, "Work", @"\\Work\Inbox", 43, "A subject", null, null, null, null, Array.Empty<ComRecipientInfo>(), "Text.", "text",
                    Array.Empty<ComAttachmentInfo>(), null, null, null, null, null),
                nameof(IOutlookSession.TrySaveAttachment) => @"C:\saved\" + store + ".pdf",
                nameof(IOutlookSession.TryDisplayItem) => new ComOpenResult(BareEntryId, "A subject", null, 43),
                nameof(IOutlookSession.TryReadContact) => new ComContact(
                    BareEntryId, null, false, null, new Dictionary<string, string>(), null, Array.Empty<ComAttachmentInfo>(), null, Array.Empty<string>()),
                nameof(IOutlookSession.TryGetMailInfo) => mail,
                nameof(IOutlookSession.TryMoveItemToFolder) => new ComMoveItemResult(
                    BareEntryId, "AB01", "Work", "Inbox", "Projects", Array.Empty<string>()),
                nameof(IOutlookSession.TryGetSendableDraftState) => new ComSendableDraftState(
                    BareEntryId, store, "Work", "Drafts", "A subject", isSent: true, null, null, Array.Empty<ComRecipientInfo>()),
                nameof(IOutlookSession.TryCreateDerivedDraft) => new ComDraftCreateResult(mail, true, false, false, null, false),
                nameof(IOutlookSession.TryUpdateDraft) => new ComDraftUpdateResult(
                    mail, new[] { "body" }, Array.Empty<string>(), Array.Empty<ComAttachmentInfo>(), Array.Empty<string>(), Array.Empty<string>(),
                    Array.Empty<string>(), true, true, false, null, false, null, null),
                nameof(IOutlookSession.TryDiscardDraft) => new ComDraftDiscardResult(
                    BareEntryId, "AB02", "Work", "Drafts", "Deleted Items", "A subject"),
                _ => throw new ArgumentException("No item is made for " + operation + ".", nameof(operation)),
            };
        }
    }
}
