// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When a bare EntryID does not open, the service looks in the other stores, and only then.
/// <para>
/// A failure after the item was opened is an answer about that item, and no other store can change it. Asking again
/// can repeat the work: <c>open_in_outlook</c> puts a window on the user's screen and can mark the mail read, and
/// <c>save_attachment</c> writes a file, once per store.
/// </para>
/// <para>
/// Both halves are held here. The second one depends on the token "ItemNotFound", which the COM layer sets where an
/// item does not open and nowhere else: without it no other store would ever be tried.
/// </para>
/// <para>
/// The session is a stand-in that counts calls and answers with the token it is given.
/// </para>
/// </summary>
public sealed class CrossStoreRetryScopeTests
{
    /// <summary>Three stores, so "stopped at the first" and "tried them all" cannot be confused.</summary>
    private static readonly ComStoreDetail[] Stores =
    {
        new ComStoreDetail("Work", "store-work", 0, true),
        new ComStoreDetail("Archive.pst", "store-archive", 3, null),
        new ComStoreDetail("Delegate", "store-delegate", 1, true),
    };

    /// <summary>A plausible bare EntryID: hex, even length, and long enough to be accepted as one.</summary>
    private static readonly string BareEntryId = new string('A', 140);

    public static TheoryData<string> Loops()
    {
        return new TheoryData<string>
        {
            nameof(IOutlookSession.TryReadItem),
            nameof(IOutlookSession.TrySaveAttachment),
            nameof(IOutlookSession.TryDisplayItem),
            nameof(IOutlookSession.TryGetSendableDraftState),
            nameof(IOutlookSession.TryGetMailInfo),
        };
    }

    [Theory]
    [MemberData(nameof(Loops))]
    public void AFailureThatIsNotAMissingItem_StopsAtTheFirstStore(string operation)
    {
        // Any other token means that a store opened the item and then refused. The other stores cannot improve on
        // that.
        CountingSession session = new CountingSession("COMException 0x80040111");
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        Drive(service, operation);

        Assert.Equal(1, session.CallsTo(operation));
    }

    [Theory]
    [MemberData(nameof(Loops))]
    public void AnItemThatIsNowhere_IsLookedForInEveryStore(string operation)
    {
        // If the token did not arrive, the loop would stand there and never run, and an item in another store would
        // be answered with a bare COM code.
        CountingSession session = new CountingSession(ComErrorTokens.ItemNotFound);
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        Drive(service, operation);

        // One attempt with no store, then one per store, all of them failing to find it.
        Assert.Equal(1 + Stores.Length, session.CallsTo(operation));
    }

    [Theory]
    [MemberData(nameof(Loops))]
    public void AnEmptyFailureReason_StopsAtTheFirstStore(string operation)
    {
        // A failure without a reason does not say that the item is elsewhere.
        CountingSession session = new CountingSession(null);
        using MailService service = new MailService(new DirectGateway(session.AsSession));

        Drive(service, operation);

        Assert.Equal(1, session.CallsTo(operation));
    }

    /// <summary>Calls the tool that owns each loop. All five end in a failure; the loop is what is looked
    /// at.</summary>
    private static void Drive(MailService service, string operation)
    {
        try
        {
            switch (operation)
            {
                case nameof(IOutlookSession.TryReadItem):
                    _ = service.Read(BareEntryId);
                    break;
                case nameof(IOutlookSession.TrySaveAttachment):
                    // save_attachment takes only a folder inside the download folder. This one is never made: the COM
                    // session makes it, and that is a stand-in here.
                    _ = service.SaveAttachment(BareEntryId, 1, "never-written");
                    break;
                case nameof(IOutlookSession.TryDisplayItem):
                    _ = service.OpenInOutlook(BareEntryId);
                    break;
                case nameof(IOutlookSession.TryGetSendableDraftState):
                    _ = service.Send(BareEntryId);
                    break;
                case nameof(IOutlookSession.TryGetMailInfo):
                    // archive_mail answers per item and does not throw.
                    _ = service.ArchiveMail(new[] { BareEntryId });
                    break;
                default:
                    throw new ArgumentException("No entry point wired for '" + operation + "'.", nameof(operation));
            }
        }
        catch (InvalidOperationException)
        {
            // Expected: nothing opened the item, so the tool reports that it could not.
        }
    }

    /// <summary>
    /// A session that finds nothing, counts how often it was asked, and gives the reason that the test chose.
    /// </summary>
    private sealed class CountingSession
    {
        private readonly Dictionary<string, int> _calls = new Dictionary<string, int>(StringComparer.Ordinal);

        internal CountingSession(string? failureReason)
        {
            AsSession = ForwardingSession.Create(
                (member, args) =>
                {
                    Record(member.Name);
                    if (string.Equals(member.Name, nameof(IOutlookSession.GetStoreDetails), StringComparison.Ordinal))
                    {
                        return Stores;
                    }

                    // The failure reason the test chose goes in the finder's out error.
                    ParameterInfo[] parameters = member.GetParameters();
                    for (int i = 0; args != null && i < parameters.Length && i < args.Length; i++)
                    {
                        if (parameters[i].IsOut
                            && parameters[i].ParameterType.GetElementType() == typeof(string)
                            && string.Equals(parameters[i].Name, "error", StringComparison.Ordinal))
                        {
                            args[i] = failureReason;
                        }
                    }

                    return null;
                },
                defaultsForTheRest: true);
        }

        internal IOutlookSession AsSession { get; }

        internal int CallsTo(string operation)
        {
            lock (_calls)
            {
                return _calls.TryGetValue(operation, out int count) ? count : 0;
            }
        }

        private void Record(string operation)
        {
            lock (_calls)
            {
                _calls[operation] = (_calls.TryGetValue(operation, out int count) ? count : 0) + 1;
            }
        }
    }
}
