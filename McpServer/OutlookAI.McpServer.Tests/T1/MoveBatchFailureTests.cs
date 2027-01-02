// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One mail of a <c>move_mail</c> or <c>archive_mail</c> batch fails in a way that no refusal names, and the answer
/// still says what became of every mail. If such a failure ended the whole call, the new ids of the mails moved before
/// it would be lost.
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
    [InlineData("NotMoved:COMException 0x80040119", MutationOutcome.Unchanged, "The same call can be sent again.")]
    [InlineData("COMException 0x80040119", MutationOutcome.Unknown, "WHETHER THE MOVE TOOK EFFECT IS UNKNOWN")]
    public void AMoveThatOutlookAnswersWithAnError_SaysOfThatMailWhereItIs_AndIsNotAskedForAgain(string refusal, string outcome, string said)
    {
        foreach (bool archive in new[] { false, true })
        {
            int moves = 0;
            using MailService service = new MailService(Gateway(call => (moves = call) > 0, refusedSecond: refusal));

            IReadOnlyList<MoveItemView> items = Move(service, archive);

            Assert.Equal(new[] { true, false, true }, items.Select(i => i.Ok));
            Assert.Equal((outcome, 3), (items[1].Outcome, moves));
            Assert.Contains(said, items[1].Error!, StringComparison.Ordinal);
            Assert.Contains("COMException 0x80040119", items[1].Error!, StringComparison.Ordinal);
        }
    }

    /// <summary>It is not asked for again: under its old id it opens no more, or opens as it was before the move.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AMovedMailWithoutItsNewId_IsSaidToHaveMoved_AndHowToFindIt(bool archive)
    {
        using MailService service = new MailService(Gateway(_ => true, secondWithoutItsId: true));

        IReadOnlyList<MoveItemView> items = Move(service, archive);

        Assert.Equal(new[] { true, false, true }, items.Select(i => i.Ok));
        Assert.Equal((MutationOutcome.Applied, null), (items[1].Outcome, items[1].NewEntryId));
        Assert.Contains("WAS moved", items[1].Error!, StringComparison.Ordinal);
        Assert.Contains("search for it", items[1].Error!, StringComparison.Ordinal);
        Assert.Contains("toFolder=\"Projects\"", Assert.Single(AuditLines.Of(Mails[1]), l => l.Contains("fromFolder=\"Inbox\"", StringComparison.Ordinal)
            && l.Contains(archive ? " op=archive_mail " : " op=move_mail ", StringComparison.Ordinal) && !l.Contains("newEntryId=", StringComparison.Ordinal)), StringComparison.Ordinal);
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(false)]
    [InlineData(true)]
    public void AHitWhoseMailIsNotFoundInTime_FailsAlone_AndTheOthersKeepTheirNewIds(bool archive)
    {
        foreach (Exception failure in new[]
            { new TimeoutException("40 s"), FailureFor("no rights, over the pipe"), FailureFor("the host died"), FailureFor(nameof(OutlookNotRespondingException)) })
        {
            SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
            using MailService service = Searched(world, inbox, 3, out string[] hits);
            world.Before = (step, nth) => _ = step == "find" && nth == 2 ? throw failure : true;

            IReadOnlyList<MoveItemView> items = Move(service, world, inbox, hits, archive);

            Assert.Equal(new[] { true, false, true }, items.Select(i => i.Ok));
            Assert.All(new[] { items[0], items[2] }, i => Assert.NotNull(i.NewEntryId));
            Assert.Equal(MutationOutcome.Unchanged, items[1].Outcome);
            Assert.Equal(
                failure is TimeoutException and not OutlookNotReadyException ? MailService.NotMovedInTimeMessage("40 s", archiveFolderAsked: false) : failure.Message,
                items[1].Error);
        }
    }

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(false)]
    [InlineData(true)]
    public void FindingTheMailOfAHit_TakesFromTheTimeOfTheBatch(bool archive)
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        using MailService service = Searched(world, inbox, 1, out string[] hits);
        world.Before = (step, _) => Thread.Sleep(step == "find" ? 200 : 0);
        List<int> budgets = world.Gateway!.Budgets;
        budgets.Clear();

        Assert.True(Assert.Single(Move(service, world, inbox, hits, archive)).Ok);

        Assert.Equal(archive ? 4 : 2, budgets.Count);
        Assert.InRange(budgets[0], 1, MailService.MoveBatchBudgetMs);
        Assert.InRange(budgets[1], 1, budgets[0] - 150);
    }

    /// <summary>So many mails that a search found, each of which Outlook is asked for only when a tool needs it.</summary>
    private static MailService Searched(SearchWorld world, SearchWorld.Folder inbox, int mails, out string[] hits)
    {
        for (int i = 1; i <= mails; i++)
        {
            world.PutIndexed(inbox, SearchWorld.Word + " " + i, SearchWorld.Noon.AddHours(-i));
        }

        MailService service = world.Service();
        hits = service.Search(SearchWorld.Request()).Hits.Select(h => h.Id).ToArray();
        Assert.Equal(mails, hits.Length);
        return service;
    }

    private static IReadOnlyList<MoveItemView> Move(MailService service, SearchWorld world, SearchWorld.Folder inbox, string[] hits, bool archive) => archive
        ? service.ArchiveMail(hits).Items
        : service.MoveMail(hits, inbox.Mailbox.Holding(world, "Filed", 0).Id).Items;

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
        (int Moved, int Failed, IReadOnlyList<string>? Advice) all;
        try
        {
            if (archive)
            {
                ArchiveMailOutcome outcome = service.ArchiveMail(Mails);
                (items, all) = (outcome.Items, (outcome.Archived, outcome.Failed, outcome.Advice));
            }
            else
            {
                MoveMailOutcome outcome = service.MoveMail(Mails, TestFolders.FolderId("Work", "Projects"));
                (items, all) = (outcome.Items, (outcome.Moved, outcome.Failed, outcome.Advice));
            }
        }
        finally
        {
            held?.Dispose();
        }

        // All that puts it back is there, and it counts as moved.
        Assert.All(items, item => Assert.False(item.Ok));
        Assert.Equal(MutationOutcome.Applied, items[0].Outcome);
        Assert.Contains("WAS moved", items[0].Error!, StringComparison.Ordinal);
        Assert.Equal((Mails[0], Mails[0] + "11"), (items[0].OldEntryId, items[0].NewEntryId));
        Assert.Equal(TestFolders.FolderId("Work", "Inbox"), items[0].FromFolderId);
        Assert.Equal((1, 2), (all.Moved, all.Failed));
        Assert.Equal(new[] { MailService.MoveEntryIdAdvice }, all.Advice);
        Assert.All(items.Skip(1), item =>
        {
            Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
            Assert.StartsWith("Not attempted", item.Error!, StringComparison.Ordinal);
        });
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void TheIdOfAHitThatMovedWithoutItsAuditLine_IsStillThatMails()
    {
        AuditLog.Append("batch_test");
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        using MailService service = Searched(world, inbox, 1, out string[] hits);
        FileStream? held = null;
        world.MoveRefused = _ =>
        {
            held ??= AuditIsolation.HoldTheLog();
            return null;
        };
        MoveItemView moved;
        try
        {
            moved = Assert.Single(Move(service, world, inbox, hits, archive: false));
        }
        finally
        {
            held?.Dispose();
        }

        Assert.Equal((false, MutationOutcome.Applied), (moved.Ok, moved.Outcome));
        MoveItemView back = Assert.Single(service.MoveMail(hits, moved.FromFolderId).Items);
        Assert.Equal((true, moved.NewEntryId), (back.Ok, back.OldEntryId));
    }

    [Fact]
    public void ArchivingAMail_GivesEachCallWhatTheOnesBeforeItLeft()
    {
        DirectGateway gateway = Gateway(_ => true, readsTakeMs: 200);
        using MailService service = new MailService(gateway);

        Assert.True(Assert.Single(service.ArchiveMail(new[] { Mails[0] }).Items).Ok);

        Assert.Equal(3, gateway.Budgets.Count);
        Assert.InRange(gateway.Budgets[1], 1, gateway.Budgets[0] - 150);
        Assert.InRange(gateway.Budgets[2], 1, gateway.Budgets[1] - 150);
    }

    /// <summary>One mail can get this too, behind a long call: "a smaller batch" would be no help there.</summary>
    [Fact]
    public void AMailThatWasNotAttempted_IsToldWhichTimeWasOver_AndToCallAgain()
    {
        string minutes = (MailService.MoveBatchBudgetMs / 60_000).ToString(System.Globalization.CultureInfo.InvariantCulture);
        Assert.Contains("the " + minutes + " minutes in which one call starts its moves were over", MailService.BatchBudgetExhaustedMessage, StringComparison.Ordinal);
        Assert.EndsWith("Call again with the rest.", MailService.BatchBudgetExhaustedMessage, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ArchivingAMail_WhoseTimeRunsOutBeforeTheMove_IsReportedAsNotAttempted(bool folderKnown)
    {
        int moves = 0;
        DirectGateway gateway = Gateway(call => (moves = call) > 0, readsTakeMs: 200);
        using MailService service = new MailService(gateway);
        Dictionary<string, (ComArchiveFolderInfo? Info, string? Error, string? Created)> known = new();
        if (folderKnown)
        {
            known["store-work"] = (ArchiveFolder, null, null);
        }

        // Private: through archive_mail a mail gets this little time only after minutes of others.
        object?[] args = { Mails[0], known, MailService.MinimumItemBudgetMs + 100, null };
        MoveItemView item = (MoveItemView)typeof(MailService)
            .GetMethod("ArchiveOne", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(service, args)!;

        Assert.Equal(MailService.BatchBudgetExhaustedMessage, item.Error);
        Assert.Equal(MutationOutcome.Unchanged, item.Outcome);
        Assert.Single(gateway.Budgets);
        Assert.Equal(0, moves);
    }

    [Theory]
    [InlineData(nameof(IOutlookSession.TryGetMailInfo), false)]
    [InlineData(nameof(IOutlookSession.TryResolveOrCreateArchiveFolder), true)]
    public void ArchivingAMail_ThatFailsBeforeTheMoveIsAskedFor_SaysThatItWasNotMoved(string failsIn, bool archiveFolderAsked)
    {
        foreach (Exception failure in new Exception[] { new TimeoutException("40 s"), new UnauthorizedAccessException("You do not have permission.") })
        {
            int moves = 0;
            using MailService service = new MailService(Gateway(call => (moves = call) > 0, fails: (failsIn, failure)));

            MoveItemView item = Assert.Single(service.ArchiveMail(new[] { Mails[0] }).Items);

            Assert.Equal((false, MutationOutcome.Unchanged, 0), (item.Ok, item.Outcome, moves));
            Assert.Equal(failure is TimeoutException ? MailService.NotMovedInTimeMessage("40 s", archiveFolderAsked) : failure.Message, item.Error);
        }
    }

    private static readonly ComArchiveFolderInfo ArchiveFolder =
        new ComArchiveFolderInfo("Work", "store-work", "folder-archive", "Archive", "Archive", "designated");

    private static IReadOnlyList<MoveItemView> Move(MailService service, bool archive) => archive
        ? service.ArchiveMail(Mails).Items
        : service.MoveMail(Mails, TestFolders.FolderId("Work", "Projects")).Items;

    /// <summary>A service over a session whose moves ask <paramref name="onMove"/> first, with the move's number from 1.</summary>
    private static MailService Service(Func<int, bool> onMove) => new MailService(Gateway(onMove));

    private static DirectGateway Gateway(
        Func<int, bool> onMove, int readsTakeMs = 0, (string In, Exception With)? fails = null, string? refusedSecond = null,
        bool secondWithoutItsId = false)
    {
        int moves = 0;
        return new DirectGateway(ForwardingSession.Create(Answer, defaultsForTheRest: true));

        object? Answer(MethodInfo method, object?[]? args)
        {
            if (method.Name == fails?.In)
            {
                throw fails.Value.With;
            }

            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryGetMailInfo):
                    Thread.Sleep(readsTakeMs);
                    return new ComDraftInfo(
                        (string)args![0]!, "Work", "store-work", "Inbox", "folder-inbox", "A subject", null, null, null,
                        Array.Empty<ComRecipientInfo>());
                case nameof(IOutlookSession.TryResolveOrCreateArchiveFolder):
                    Thread.Sleep(readsTakeMs);
                    return ArchiveFolder;
                case nameof(IOutlookSession.TryMoveItemToFolder):
                    _ = onMove(++moves);
                    if (moves == 2 && refusedSecond != null)
                    {
                        args![Array.FindIndex(method.GetParameters(), p => p.IsOut)] = refusedSecond;
                        return null;
                    }

                    string id = (string)args![0]!;
                    return new ComMoveItemResult(
                        id, moves == 2 && secondWithoutItsId ? null : id + "11", "Work", "Inbox", "Projects", Array.Empty<string>(),
                        TestFolders.FolderEntryId("Work", "Inbox"));
                default:
                    return null;
            }
        }
    }
}
