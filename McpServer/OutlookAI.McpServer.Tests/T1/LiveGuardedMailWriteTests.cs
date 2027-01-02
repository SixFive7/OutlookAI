// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The writes to a mail on the Exchange VM's test account, in the test process (<see cref="LiveGuardedOutlookSession"/>): what
/// reaches the product's session and what is refused before it.
/// </summary>
public sealed class LiveGuardedMailWriteTests
{
    private const string RealMailbox = "real-mailbox@example.invalid";
    private const string HubStoreId = "hub-store-id";
    private const string SavedEntryId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF02";
    private const string NotThere = ComErrorTokens.ItemNotFound;
    private const string DidNotRead = "COMException 0x80004005";
    private static readonly string InHub = TestFolders.FolderEntryId(Hub, "Inbox/Test folder");
    private static readonly string Elsewhere = TestFolders.FolderEntryId(RealMailbox, "Inbox");
    private static readonly ComDraftBody Body = ComDraftBody.FromText("made up");

    /// <summary>Every write of the session that names a mail, and the call that makes it.</summary>
    private static readonly Dictionary<string, Action<IOutlookSession>> Writes = new(StringComparer.Ordinal)
    {
        [nameof(IOutlookSession.TryDisplayItem)] = s => s.TryDisplayItem(EntryId, null, out _),
        [nameof(IOutlookSession.TryMoveItemToFolder)] = s => s.TryMoveItemToFolder(EntryId, null, InHub, out _),
        [nameof(IOutlookSession.TryCreateDerivedDraft)] = s => s.TryCreateDerivedDraft(
            EntryId, null, ComDerivedDraftKind.Forward, new[] { Hub }, Body, false, null, null, out _, out _),
        [nameof(IOutlookSession.TryUpdateDraft)] = s => s.TryUpdateDraft(
            EntryId, null, Body, null, null, null, null, null, null, null, Array.Empty<string>(), Array.Empty<string>(), null, false, out _),
        [nameof(IOutlookSession.TryDiscardDraft)] = s => s.TryDiscardDraft(EntryId, null, out _),
        [nameof(IOutlookSession.TrySaveOpenDraft)] = s => s.TrySaveOpenDraft(EntryId, null, out _),
        [nameof(IOutlookSession.TrySendDraft)] = s => s.TrySendDraft(EntryId, null, "hash", null, out _),
    };

    public static TheoryData<string> EveryWrite => new(Writes.Keys);

    /// <summary>
    /// A guarded session of a profile with the hub. Every reading of a mail answers by its store through
    /// <paramref name="reading"/>: the mailbox it is in, or why it was not read. A draft that a write saved answers through
    /// <paramref name="savedReading"/> when a test gives one.
    /// </summary>
    private static LiveGuardedOutlookSession Session(
        List<string> written,
        Func<string?, (string? Store, string? Error)> reading,
        string recipient = Hub,
        bool recipientsComplete = true,
        Func<string?, (string? Store, string? Error)>? savedReading = null)
    {
        ComRecipientInfo[] recipients = { new("to", "made up", recipient) };
        Func<object?[]?, object?> Answer(int error, Func<string, object> item) => args =>
        {
            (string? store, string? why) = ((string?)args![0] == SavedEntryId ? savedReading! : reading)((string?)args[1]);
            args[error] = why;
            return store == null ? null : item(store);
        };

        IOutlookSession inner = StandInSession.Create(new[] { new ComStoreDetail(Hub, HubStoreId, 0, true) }, script: s =>
        {
            s.Answering(nameof(IOutlookSession.TryReadItem), Answer(4, store => new ComItemDetail(
                EntryId, store, null, 43, Subject, "made up", Hub, null, null, recipients, string.Empty, 0, "text", Array.Empty<ComAttachmentInfo>(),
                null, null, null, null, null, recipientsComplete: recipientsComplete)));
            s.Answering(nameof(IOutlookSession.TryGetSendableDraftState), Answer(2, store => new ComSendableDraftState(
                EntryId, null, store, null, Subject, false, string.Empty, Hub, recipients, recipientsComplete: recipientsComplete)));
            s.Answering(nameof(IOutlookSession.TryGetMailInfo), Answer(2, store => new ComDraftInfo(
                SavedEntryId, store, null, null, null, Subject, Hub, null, null, recipients, recipientsComplete: recipientsComplete)));
            foreach (string write in Writes.Keys)
            {
                s.Answering(write, args =>
                {
                    written.Add(write);
                    if (write == nameof(IOutlookSession.TryCreateDerivedDraft))
                    {
                        args![^2] = savedReading == null ? null : SavedEntryId;
                    }

                    return write == nameof(IOutlookSession.TrySaveOpenDraft) ? false : null;
                });
            }
        });
        return new LiveGuardedOutlookSession(inner, new LiveRunItemCheck(Hub, Marker, new RecipientAllowlist(new[] { Hub }, Marker)));
    }

    private static void Refused(List<string> written, Action write, string refused = LiveRunItemCheck.Refused)
    {
        Assert.StartsWith(refused, Assert.Throws<InvalidOperationException>(write).Message, StringComparison.Ordinal);
        Assert.Empty(written);
    }

    [Fact]
    public void AMove_GoesToAFolderOfTheHubAlone()
    {
        List<string> written = new();
        LiveGuardedOutlookSession session = Session(written, _ => (Hub, null));

        foreach (string folder in new[] { Elsewhere, "00" })
        {
            Refused(written, () => session.TryMoveItemToFolder(EntryId, null, folder, out _));
            Refused(written, () => session.TryMoveItemToFolder(EntryId, HubStoreId, folder, out _, anyClass: true));
        }

        session.TryMoveItemToFolder(EntryId, null, InHub, out _);
        Assert.Equal(new[] { nameof(IOutlookSession.TryMoveItemToFolder) }, written);
    }

    [Theory]
    [MemberData(nameof(EveryWrite))]
    public void AMailThatOpensAndCannotBeRead_IsNotWritten(string write)
    {
        List<string> written = new();
        Refused(written, () => Writes[write](Session(written, _ => (null, DidNotRead))));

        // The first store opened it, so what the hub says of the same ID does not count.
        Refused(written, () => Writes[write](Session(written, store => (null, store == null ? DidNotRead : NotThere))));
        Refused(written, () => Writes[write](Session(written, store => (null, store == null ? NotThere : DidNotRead))));
    }

    [Theory]
    [MemberData(nameof(EveryWrite))]
    public void AMailThatIsNowhere_IsTheProductsToAnswer_AndOneInTheHubIsJudgedThere(string write)
    {
        List<string> written = new();
        Writes[write](Session(written, _ => (null, NotThere)));
        Assert.Equal(new[] { write }, written);

        written.Clear();
        Writes[write](Session(written, store => store == HubStoreId ? (Hub, null) : (null, NotThere)));
        Assert.Equal(new[] { write }, written);

        written.Clear();
        Refused(written, () => Writes[write](Session(written, _ => (RealMailbox, null))));
    }

    [Fact]
    public void ADraftWhoseRecipientsWereNotAllRead_IsNotSent()
    {
        List<string> written = new();
        Refused(
            written, () => Session(written, _ => (Hub, null), recipientsComplete: false).TrySendDraft(EntryId, null, "hash", null, out _), RecipientAllowlist.Refused);
        Refused(
            written, () => Session(written, _ => (Hub, null), recipientsComplete: false).TryCreateDerivedDraft(
                EntryId, null, ComDerivedDraftKind.ReplyAll, Array.Empty<string>(), Body, false, null, null, out _, out _), RecipientAllowlist.Refused);
    }

    [Theory]
    [InlineData(Hub, null, null)]
    [InlineData("person@example.invalid", null, RecipientAllowlist.Refused)]
    [InlineData(Hub, DidNotRead, LiveRunItemCheck.Refused)]
    [InlineData(Hub, NotThere, LiveRunItemCheck.Refused)]
    public void TheDraftThatAForwardSaved_IsReadBackInTheHub_AndWhoeverItAddressesIsTheHub(string recipient, string? error, string? refused)
    {
        LiveGuardedOutlookSession session = Session(
            new List<string>(), _ => (Hub, null), recipient,
            savedReading: store => store == HubStoreId && error == null ? (Hub, null) : (null, error ?? NotThere));
        void Forward()
        {
            session.TryCreateDerivedDraft(EntryId, null, ComDerivedDraftKind.Forward, new[] { Hub }, Body, false, null, null, out _, out _);
        }

        if (refused == null)
        {
            Forward();
            return;
        }

        Assert.StartsWith(refused, Assert.Throws<InvalidOperationException>(Forward).Message, StringComparison.Ordinal);
    }
}
