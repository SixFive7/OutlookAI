using System.Reflection;

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One mail of a <c>move_mail</c> or <c>archive_mail</c> batch fails in a way no refusal names, and the answer still
/// says what became of every mail. Until 2026-12-28 such a failure ended the whole call: a mail Outlook refused to
/// move for lack of rights lost the new ids of the mails moved before it.
/// </summary>
public sealed class MoveBatchFailureTests
{
    private static readonly string[] Mails = { Mail("AB01"), Mail("AB02"), Mail("AB03") };

    private static string Mail(string start) => start + string.Concat(Enumerable.Repeat("CD02EF03AB04", 7)) + "00000000";

    /// <summary>What the second mail ends with, and what became of it.</summary>
    public static TheoryData<string, string, bool> Failures => new()
    {
        { "no rights", MutationOutcome.Unknown, false },
        { "no rights", MutationOutcome.Unknown, true },
        { "no rights, over the pipe", MutationOutcome.Unknown, false },
        { "no rights, over the pipe", MutationOutcome.Unknown, true },
        { "the host died", MutationOutcome.Unknown, false },
        { "the host died", MutationOutcome.Unknown, true },
        { nameof(ComHostStartingException), MutationOutcome.Unchanged, false },
        { nameof(ComHostStartingException), MutationOutcome.Unchanged, true },
        { nameof(ComHostUnresponsiveException), MutationOutcome.Unchanged, false },
        { nameof(OutlookNotRespondingException), MutationOutcome.Unchanged, true },
        { nameof(ComHostUnavailableException), MutationOutcome.Unchanged, false },
        { nameof(ComHostUnavailableException), MutationOutcome.Unchanged, true },
    };

    private static Exception FailureFor(string what) => what switch
    {
        "no rights" => new UnauthorizedAccessException("You do not have permission."),
        "no rights, over the pipe" => new ComHostRemoteException(nameof(UnauthorizedAccessException), "You do not have permission."),
        "the host died" => new ComHostUnavailableException("The COM host exited.", MutationOutcome.Unknown),
        _ => NotReadyFailures.Create(what),
    };

    [Theory]
    [MemberData(nameof(Failures))]
    public void OneMailsFailure_IsThatMailsOwn_AndTheOthersKeepTheirNewIds(string what, string outcome, bool archive)
    {
        using MailService service = Service(call => call == 2 ? throw FailureFor(what) : true);

        IReadOnlyList<MoveItemView> items = Move(service, archive);

        Assert.Equal(new[] { true, false, true }, items.Select(i => i.Ok));
        Assert.Equal(Mails[0] + "11", items[0].NewEntryId);
        Assert.Equal(Mails[2] + "11", items[2].NewEntryId);
        Assert.Equal(outcome, items[1].Outcome);
        Assert.Contains(FailureFor(what).Message, items[1].Error!, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMovedMailWhoseAuditLineCannotBeWritten_SaysItMoved_AndTheRestIsNotAttempted(bool archive)
    {
        AuditLog.Append("batch_test");
        FileStream? held = null;
        using MailService service = Service(call =>
        {
            held ??= AuditIsolation.HoldTheLog();
            return true;
        });

        IReadOnlyList<MoveItemView> items;
        try
        {
            items = Move(service, archive);
        }
        finally
        {
            held?.Dispose();
        }

        Assert.All(items, item => Assert.False(item.Ok));
        Assert.Equal(MutationOutcome.Applied, items[0].Outcome);
        Assert.Contains("WAS moved", items[0].Error!, StringComparison.Ordinal);
        Assert.Contains(Mails[0] + "11", items[0].Error!, StringComparison.Ordinal);
        Assert.All(items.Skip(1), item =>
        {
            Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
            Assert.StartsWith("Not attempted", item.Error!, StringComparison.Ordinal);
        });
    }

    private static IReadOnlyList<MoveItemView> Move(MailService service, bool archive) => archive
        ? service.ArchiveMail(Mails).Items
        : service.MoveMail(Mails, TestFolders.FolderId("Work", "Projects")).Items;

    /// <summary>A service over a session whose moves ask <paramref name="onMove"/> first, with the move's number from 1.</summary>
    private static MailService Service(Func<int, bool> onMove)
    {
        int moves = 0;
        return new MailService(new DirectGateway(ForwardingSession.Create(Answer, defaultsForTheRest: true)));

        object? Answer(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryGetMailInfo):
                    return new ComDraftInfo(
                        (string)args![0]!, "Work", "store-work", "Inbox", "folder-inbox", "A subject", null, null, null,
                        Array.Empty<ComRecipientInfo>());
                case nameof(IOutlookSession.TryResolveOrCreateArchiveFolder):
                    return new ComArchiveFolderInfo("Work", "store-work", "folder-archive", "Archive", "Archive", "designated");
                case nameof(IOutlookSession.TryMoveItemToFolder):
                case nameof(IOutlookSession.TryMoveItemToFolderId):
                    _ = onMove(++moves);
                    string id = (string)args![0]!;
                    return new ComMoveItemResult(id, id + "11", "Work", "Inbox", "Projects", Array.Empty<string>());
                default:
                    return null;
            }
        }
    }
}
