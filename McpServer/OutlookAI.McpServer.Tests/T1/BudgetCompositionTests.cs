// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Globalization;
using System.Reflection;
using System.Text.RegularExpressions;

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The time limits fit inside each other, and the numbers in the tool descriptions are the numbers the code uses. An inner
/// limit as long as the outer one never comes into play: the caller gets a timeout and an ended COM host in place of the
/// partial answer it was promised.
/// <para>
/// A description is a constant in an attribute, and C# cannot put a <c>const int</c> into one, so each number there is
/// written by hand. These tests build the expected words from the constant.
/// </para>
/// </summary>
public sealed class BudgetCompositionTests
{
    /// <summary>
    /// The longest subject the service takes is the one the descriptions name. An agent that is told another length writes a
    /// subject that is refused.
    /// </summary>
    [Fact]
    public void SubjectCap_IsQuotedTruthfullyInTheToolSurface()
    {
        string expected = "Max " + MailService.SubjectCharsCap.ToString(CultureInfo.InvariantCulture) + " characters";

        foreach (string tool in new[]
                 {
                     nameof(OutlookTools.ReplyDraft),
                     nameof(OutlookTools.ReplyAllDraft),
                     nameof(OutlookTools.ForwardDraft),
                 })
        {
            string hint = ParameterDescription(tool, "subject");
            Assert.True(
                hint.Contains(expected, System.StringComparison.Ordinal),
                $"{tool}'s 'subject' description must quote MailService.SubjectCharsCap "
                + $"({MailService.SubjectCharsCap}) as \"{expected}\", because that is the length the service "
                + $"actually enforces. The description reads: \"{hint}\"");
        }
    }

    /// <summary>A limit that a description names is the one of the code.</summary>
    [Theory]
    [InlineData(nameof(OutlookTools.NewDraft), "subject", "at most {0} characters", MailService.SubjectCharsCap)]
    [InlineData(nameof(OutlookTools.UpdateDraft), "subject", "at most {0} characters", MailService.SubjectCharsCap)]
    [InlineData(nameof(OutlookTools.UpdateDraft), "remove_attachments", "at most {0},", DraftAttachments.MaxRemoveNames)]
    [InlineData(nameof(OutlookTools.NewDraft), "attachments", "Max {0} files", DraftAttachments.MaxFiles)]
    [InlineData(nameof(OutlookTools.Read), null, "recipients and attachments (the first {0} of each)", MailService.RecipientsCap)]
    [InlineData(nameof(OutlookTools.Read), null, "attachments (the first {0} of each)", MailService.AttachmentsCap)]
    [InlineData(nameof(OutlookTools.Read), "max_body_chars", "max {0};", MailService.BodyCharsCap)]
    [InlineData(nameof(OutlookTools.Thread), "top", "max {0}", MailService.ThreadTopCap)]
    [InlineData(nameof(OutlookTools.ManageSignature), "name", "at most {0} characters", SignatureManager.NameMaxChars)]
    [InlineData(nameof(OutlookTools.ManageSignature), "replace", "at most {0},", SignatureManager.MaxTextEdits)]
    [InlineData(nameof(OutlookTools.ManageSignature), "pictures", "at most {0} in a call", SignatureManager.MaxPictureChanges)]
    [InlineData(nameof(OutlookTools.DiscardDraft), "id", "the last {0} drafts", ServerDraftRegistry.Capacity)]
    [InlineData(nameof(OutlookTools.FindFolder), null, "up to {0} CANDIDATES", MailService.FindFolderCandidatesCap)]
    [InlineData(nameof(OutlookTools.CreateFolder), "name", "At most {0} characters", MailService.FolderNameCharsCap)]
    [InlineData(nameof(OutlookTools.UndoContactChanges), null, "the newest {0}", MailService.ContactRunsShown)]
    [InlineData(nameof(OutlookTools.Send), "user_direction", "the first {0} characters", SendApproval.UserDirectionMaxChars)]
    [InlineData(nameof(OutlookTools.FixSearch), "user_direction", "the first {0} characters", SendApproval.UserDirectionMaxChars)]
    [InlineData(nameof(OutlookTools.MoveMail), null, "1-{0} ids", MailService.MoveIdsCap)]
    [InlineData(nameof(OutlookTools.ArchiveMail), null, "1-{0} ids", MailService.MoveIdsCap)]
    public void ALimitThatADescriptionNames_IsTheLimitOfTheCode(string tool, string? argument, string says, int limit)
    {
        Assert.Contains(
            string.Format(CultureInfo.InvariantCulture, says, limit),
            argument == null ? ToolDescription(tool) : ParameterDescription(tool, argument),
            StringComparison.Ordinal);
    }

    /// <summary>
    /// How many results <c>search</c> gives by default and at most, as its description says it. The 1 is written by hand in
    /// the code too.
    /// </summary>
    [Fact]
    public void SearchTopRange_IsQuotedTruthfullyInTheToolSurface()
    {
        string expected = "(1-" + MailService.SearchTopCap.ToString(CultureInfo.InvariantCulture)
            + ", default " + MailService.SearchTopDefault.ToString(CultureInfo.InvariantCulture) + ")";
        string hint = ParameterDescription(nameof(OutlookTools.Search), "top");

        Assert.True(
            hint.Contains(expected, System.StringComparison.Ordinal),
            $"search's 'top' description must quote MailService.SearchTopCap ({MailService.SearchTopCap}) and "
            + $"SearchTopDefault ({MailService.SearchTopDefault}) as \"{expected}\", because those are the values "
            + $"the service actually clamps to. The description reads: \"{hint}\"");
    }

    /// <summary>
    /// An argument that an agent leaves out has the value its description names, in every tool. Were it another, a search would
    /// leave out the folders below one without a word.
    /// </summary>
    [Fact]
    public void ADefaultThatADescriptionNames_IsTheValueOfAnArgumentLeftOut()
    {
        int named = 0;
        foreach (MethodInfo tool in typeof(OutlookTools).GetMethods(BindingFlags.Public | BindingFlags.Static))
        {
            foreach (ParameterInfo argument in tool.GetParameters())
            {
                Match says = Regex.Match(
                    argument.GetCustomAttribute<DescriptionAttribute>()?.Description ?? string.Empty, @"\b[Dd]efault (?<value>true|false|\d+)\b");
                if (says.Success)
                {
                    named++;
                    Assert.Equal(
                        (tool.Name, argument.Name, says.Groups["value"].Value),
                        (tool.Name, argument.Name, Convert.ToString(argument.DefaultValue, CultureInfo.InvariantCulture)!.ToLowerInvariant()));
                }
            }
        }

        Assert.True(named >= 15, "only " + named + " descriptions name a default");
    }

    /// <summary>
    /// How many attachments a draft takes and how large they may be together. Above either limit nothing is attached at all,
    /// so a wrong number in the description leads an agent to a call that cannot work.
    /// </summary>
    [Fact]
    public void AttachmentCaps_AreQuotedTruthfullyInTheToolSurface()
    {
        string expected = "Max " + DraftAttachments.MaxFiles.ToString(CultureInfo.InvariantCulture)
            + " files and " + (DraftAttachments.MaxTotalBytes / (1024 * 1024)).ToString(CultureInfo.InvariantCulture)
            + " MB";

        foreach (string tool in new[]
                 {
                     nameof(OutlookTools.NewDraft),
                     nameof(OutlookTools.ReplyDraft),
                     nameof(OutlookTools.ReplyAllDraft),
                     nameof(OutlookTools.ForwardDraft),
                     nameof(OutlookTools.UpdateDraft),
                 })
        {
            string hint = ParameterDescription(tool, "attachments");
            Assert.True(
                hint.Contains(expected, System.StringComparison.Ordinal),
                $"{tool}'s 'attachments' description must quote DraftAttachments.MaxFiles ({DraftAttachments.MaxFiles}) "
                + $"and MaxTotalBytes ({DraftAttachments.MaxTotalBytes} bytes) as \"{expected}\", because those are the "
                + $"limits the validation actually refuses on. The description reads: \"{hint}\"");
        }
    }

    /// <summary>
    /// The longest path of an attachment that the draft tools take. Outlook does not attach a file with a longer one: 304
    /// characters were refused.
    /// </summary>
    [Fact]
    public void AttachmentPathLimit_IsQuotedTruthfullyInTheToolSurface()
    {
        string expected = "a path longer than " + WindowsFileNames.MaxPathChars.ToString(CultureInfo.InvariantCulture) + " characters";

        foreach (string tool in new[]
                 {
                     nameof(OutlookTools.NewDraft),
                     nameof(OutlookTools.ReplyDraft),
                     nameof(OutlookTools.ReplyAllDraft),
                     nameof(OutlookTools.ForwardDraft),
                     nameof(OutlookTools.UpdateDraft),
                 })
        {
            string hint = ParameterDescription(tool, "attachments");
            Assert.True(
                hint.Contains(expected, System.StringComparison.Ordinal),
                $"{tool}'s 'attachments' description must quote WindowsFileNames.MaxPathChars as \"{expected}\", because "
                + $"that is the length the validation refuses above. The description reads: \"{hint}\"");
        }
    }

    /// <summary>
    /// outlook_health's description names its time limit, and that is the limit the supervisor of the COM host uses.
    /// </summary>
    [Fact]
    public void HealthProbeBudget_IsOneValueAndIsQuotedTruthfully()
    {
        Assert.Equal(ComOperationBudgets.HealthProbeDeadlineMs, MailService.HealthProbeBudgetMs);
        Assert.Equal(ComOperationBudgets.HealthProbeDeadlineMs, (int)ComHostPolicy.HealthProbeDeadlineMilliseconds);

        string expected = "gives up after "
            + (MailService.HealthProbeBudgetMs / 1000).ToString(CultureInfo.InvariantCulture) + " s";
        Assert.Contains(expected, ToolDescription(nameof(OutlookTools.OutlookHealth)), System.StringComparison.Ordinal);
    }

    /// <summary>
    /// One search is one question to the index and one check for new mail, and the two together fit inside the time after
    /// which the COM host is taken for stuck. Only the check for new mail has that long a time, because a mailbox of 50 GB
    /// needs it. With it, a <c>read</c> of an Outlook that is stuck would fail only after ten minutes.
    /// </summary>
    [Fact]
    public void SearchBudget_IsComposedFromItsPartsAndFitsTheFreshnessDeadline()
    {
        Assert.Equal((MailService.SearchIndexTimeoutSeconds * 1000) + MailService.SweepBudgetMs, MailService.SearchBudgetMs);
        Assert.True(
            MailService.SearchBudgetMs <= ComOperationBudgets.FreshnessSweepDeadlineMs,
            $"one search ({MailService.SearchBudgetMs} ms of index + sweep) must fit inside the COM host deadline for "
            + $"the class its sweep is dispatched under ({ComOperationBudgets.FreshnessSweepDeadlineMs} ms)");

        // The check really runs under that limit.
        Assert.Equal(
            ComHostOperationClass.FreshnessSweep,
            ComOperationClasses.ClassOf(nameof(IOutlookSession.SweepFoldersNewerThan)));
        Assert.Equal(
            ComOperationBudgets.FreshnessSweepDeadlineMs,
            (int)ComHostPolicy.DeadlineFor(ComHostOperationClass.FreshnessSweep, null));

        Assert.True(
            MailService.SearchIndexTimeoutSeconds <= OleDbIndexClient.DefaultCommandTimeoutSeconds,
            "the search path must not ask for MORE index time than the client's own default");
    }

    /// <summary>A move of many mails has one time limit for all of them, beside the one of each call to Outlook.</summary>
    [Fact]
    public void MoveBatchBudget_BoundsTheWholeBatchNotJustOneItem()
    {
        Assert.True(MailService.MoveBatchBudgetMs > 0);

        // Strictly below, so that a batch that took long and an Outlook that stopped answering stay two things. The limit is
        // looked at before each item. A move that has its turn still gets the whole deadline of its own
        // (ComHostPolicy.DeadlineAfterQueue).
        Assert.True(
            MailService.MoveBatchBudgetMs < ComOperationBudgets.OperationDeadlineMs,
            $"the move batch budget ({MailService.MoveBatchBudgetMs} ms) must be strictly inside the COM host's hard "
            + $"operation deadline ({ComOperationBudgets.OperationDeadlineMs} ms)");

        Assert.True(
            MailService.MoveBatchBudgetMs < (long)MailService.MoveIdsCap * ComOperationBudgets.OperationDeadlineMs,
            "the budget of a whole batch must be smaller than the deadlines of its items together");

        // With less time left than this an item is not started and is reported so. The COM host would refuse it as a bare
        // timeout.
        Assert.True(
            MailService.MinimumItemBudgetMs > 0 && MailService.MinimumItemBudgetMs < MailService.MoveBatchBudgetMs,
            "the per-item floor must be positive and inside the batch budget");
    }

    /// <summary>
    /// The time to start the COM host follows the deadline of the call and is never longer than its own limit. It has a
    /// floor, so that a short deadline in a test does not already fail at the start of the host.
    /// </summary>
    [Theory]
    [InlineData(0L, ComHostPolicy.HandshakeFloorMilliseconds)]
    [InlineData(1L, ComHostPolicy.HandshakeFloorMilliseconds)]
    [InlineData(4_000L, ComHostPolicy.HandshakeFloorMilliseconds)]
    [InlineData(ComHostPolicy.HandshakeFloorMilliseconds, ComHostPolicy.HandshakeFloorMilliseconds)]
    [InlineData(ComHostPolicy.HandshakeFloorMilliseconds + 1, ComHostPolicy.HandshakeFloorMilliseconds + 1)]
    [InlineData(20_000L, 20_000L)]
    [InlineData(ComHostPolicy.HandshakeBudgetMilliseconds, ComHostPolicy.HandshakeBudgetMilliseconds)]
    [InlineData(ComHostPolicy.HandshakeBudgetMilliseconds + 1, ComHostPolicy.HandshakeBudgetMilliseconds)]
    [InlineData(120_000L, ComHostPolicy.HandshakeBudgetMilliseconds)]
    public void HandshakeBudget_FollowsTheDeadlineBetweenItsFloorAndItsCeiling(long deadline, long expected)
    {
        Assert.Equal(expected, ComHostPolicy.HandshakeBudgetFor(deadline));
    }

    /// <summary>
    /// A limit that the caller set counts for the start of the COM host as well, also below the floor. <c>outlook_health</c>
    /// promises to give up after 5 s, and the host's start comes before the clock of the call, so the floor would be added to
    /// those 5 s.
    /// </summary>
    [Theory]
    // outlook_health's own limit.
    [InlineData(ComOperationBudgets.HealthProbeDeadlineMs, ComOperationBudgets.HealthProbeDeadlineMs)]
    [InlineData(1L, 1L)]
    [InlineData(ComHostPolicy.HandshakeFloorMilliseconds, ComHostPolicy.HandshakeFloorMilliseconds)]
    // Above the floor nothing changes.
    [InlineData(20_000L, 20_000L)]
    // The longest start counts for every caller.
    [InlineData(ComHostPolicy.HandshakeBudgetMilliseconds + 1, ComHostPolicy.HandshakeBudgetMilliseconds)]
    [InlineData(600_000L, ComHostPolicy.HandshakeBudgetMilliseconds)]
    // No limit is not "no time to start".
    [InlineData(0L, ComHostPolicy.HandshakeFloorMilliseconds)]
    [InlineData(-1L, ComHostPolicy.HandshakeFloorMilliseconds)]
    public void HandshakeBudget_GivesWayToABudgetTheCallerDeclared(long deadline, long expected)
    {
        Assert.Equal(expected, ComHostPolicy.HandshakeBudgetFor(deadline, callerDeclaredBudget: true));

        // Without a limit of the caller the floor stays: that is a test that shortens the deadline to see the timeout.
        Assert.Equal(
            ComHostPolicy.HandshakeFloorMilliseconds,
            ComHostPolicy.HandshakeBudgetFor(ComOperationBudgets.HealthProbeDeadlineMs, callerDeclaredBudget: false));
    }

    /// <summary>
    /// Only a call that hangs counts as a hang. A limit that the caller set says how much work there may be, and when it runs
    /// out that does not count toward the breaker. Otherwise two ordinary slow searches of a large mailbox would open it, and
    /// every call to Outlook would fail for as long as it stays open.
    /// </summary>
    [Fact]
    public void OnlyAHangDetectorExpiring_CountsTowardTheBreaker()
    {
        // The check for new mail and the walk of a thread: their limits lie below the deadline of the class they are sent
        // under.
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.FreshnessSweep, MailService.SweepBudgetMs));
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.FreshnessSweep, MailService.ThreadWalkBudgetMs));
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.Operation, MailService.MoveBatchBudgetMs));

        // Under the class of the ordinary calls the same limit lies above the deadline, and a slow check would be taken for a
        // stuck Outlook.
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.Operation, MailService.SweepBudgetMs));

        // No limit of the caller: what runs out is the time after which a call counts as stuck.
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.Operation, null));
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.Operation, 0));
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.Connect, null));

        // outlook_health brings its 5 s along, and a helper that is still connecting does not answer within them either.
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.Operation, ComOperationBudgets.HealthProbeDeadlineMs));
    }

    /// <summary>Both ends of the pipe wait for each other equally long.</summary>
    [Fact]
    public void HandshakeBudget_IsSharedByBothEndsOfThePipe()
    {
        Assert.Equal(ComOperationBudgets.HandshakeBudgetMs, (int)ComHostPolicy.HandshakeBudgetMilliseconds);

        // The COM host has its own half as a private constant.
        FieldInfo? childField = typeof(ComHostPolicy).Assembly
            .GetType("OutlookAI.ComHost.Program", throwOnError: false)
            ?.GetField("ConnectTimeoutMs", BindingFlags.NonPublic | BindingFlags.Static);
        Assert.NotNull(childField);
        Assert.Equal(ComOperationBudgets.HandshakeBudgetMs, (int)childField!.GetRawConstantValue()!);
    }

    /// <summary>
    /// A call gets no more than what is left of the time for the whole operation. With almost nothing left it is not sent at
    /// all: a deadline that short would end a host that is well.
    /// </summary>
    [Theory]
    // No time for the whole: the call keeps its own.
    [InlineData(120_000L, null, 120_000L)]
    // Time for the whole that was hardly used does not shorten the call, and a millisecond that passed does not turn 4,000
    // into 3,999 in the message that a person reads.
    [InlineData(120_000L, 120_000L, 120_000L)]
    [InlineData(4_000L, 3_999L, 4_000L)]
    [InlineData(120_000L, 119_500L, 120_000L)]
    // Time for the whole that was used does.
    [InlineData(120_000L, 30_000L, 30_000L)]
    [InlineData(120_000L, 29_001L, 30_000L)]
    // The call's own time counts when it is the shorter of the two.
    [InlineData(5_000L, 30_000L, 5_000L)]
    // At the least time a call is sent with, and below it.
    [InlineData(120_000L, (long)ComOperationBudgets.MinimumDispatchDeadlineMs, (long)ComOperationBudgets.MinimumDispatchDeadlineMs)]
    [InlineData(120_000L, ComOperationBudgets.MinimumDispatchDeadlineMs - 1L, 0L)]
    [InlineData(120_000L, 0L, 0L)]
    public void EffectiveDeadline_ShrinksToTheAggregateAndRefusesBelowTheDispatchFloor(
        long callDeadline, long? remainingAggregate, long expected)
    {
        Assert.Equal(expected, ComHostPolicy.EffectiveDeadlineMilliseconds(callDeadline, remainingAggregate));
    }

    /// <summary>
    /// The shortest text taken for a raw EntryID is as long as the shortest EntryID a mail can have in MAPI.
    /// </summary>
    [Fact]
    public void RawEntryIdFloor_IsDerivedFromTheMapiEntryIdLength()
    {
        Assert.Equal(EntryIdCodec.MessageEntryIdLength * 2, MailService.MinRawEntryIdHexChars);

        // It keeps hit ids out, so it has to stay far longer than one.
        Assert.True(MailService.MinRawEntryIdHexChars > "h999999".Length * 2);
    }

    /// <summary>
    /// The two caches that describe one profile run out together, so that one does not contradict the other.
    /// </summary>
    [Fact]
    public void StoreDetailsAndFolderPathCaches_ShareOneTimeToLive()
    {
        System.TimeSpan storeTtl = ReadPrivateTimeSpan("StoreDetailsCacheTtl");
        System.TimeSpan folderTtl = ReadPrivateTimeSpan("FolderPathCacheTtl");
        Assert.Equal(storeTtl, folderTtl);
        Assert.True(storeTtl > System.TimeSpan.Zero);
    }

    private static System.TimeSpan ReadPrivateTimeSpan(string name)
    {
        FieldInfo field = typeof(MailService).GetField(name, BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new System.InvalidOperationException($"MailService.{name} not found");
        return (System.TimeSpan)field.GetValue(null)!;
    }

    /// <summary>A tool method's [Description] on <see cref="OutlookTools"/>, for other tests too.</summary>
    internal static string ToolDescription(string methodName)
    {
        MethodInfo method = typeof(OutlookTools).GetMethod(methodName, BindingFlags.Public | BindingFlags.Static)
            ?? throw new System.InvalidOperationException($"OutlookTools.{methodName} not found");
        return method.GetCustomAttribute<DescriptionAttribute>()?.Description
            ?? throw new System.InvalidOperationException($"OutlookTools.{methodName} carries no [Description]");
    }

    /// <summary>
    /// The [Description] of one argument of a tool method on <see cref="OutlookTools"/>, for other tests too.
    /// </summary>
    internal static string ParameterDescription(string methodName, string parameterName)
    {
        MethodInfo method = typeof(OutlookTools).GetMethod(methodName, BindingFlags.Public | BindingFlags.Static)
            ?? throw new System.InvalidOperationException($"OutlookTools.{methodName} not found");
        ParameterInfo parameter = method.GetParameters().FirstOrDefault(p => p.Name == parameterName)
            ?? throw new System.InvalidOperationException($"OutlookTools.{methodName} has no '{parameterName}' parameter");
        return parameter.GetCustomAttribute<DescriptionAttribute>()?.Description
            ?? throw new System.InvalidOperationException($"'{parameterName}' carries no [Description]");
    }
}
