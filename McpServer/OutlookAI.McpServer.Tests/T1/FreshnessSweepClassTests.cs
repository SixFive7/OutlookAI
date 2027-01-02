// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The check of recent mail may take ten minutes, and no other tool may.
/// <para>
/// A budget at or above the deadline of its class counts as an Outlook that hangs
/// (<c>ComHostPolicy.TimeoutIndicatesUnresponsiveness</c>), and two in a row make every call fail at once for a while. So
/// the check has a class of its own. In the ordinary class every slow search of a large mailbox would count as a hang; with
/// a longer ordinary deadline <c>read</c>, <c>move_mail</c> and <c>list_folders</c> would need eleven minutes to find one.
/// </para>
/// <para>
/// A quick tool that gets the long deadline gives no error and shows only on a PC whose Outlook hangs. So these tests go
/// over every method of the contract and name the one that has it.
/// </para>
/// </summary>
public sealed class FreshnessSweepClassTests
{
    /// <summary>The deadline of a call that brings no budget of its own, as <c>RemoteSessionProxy.Invoke</c> works it out.</summary>
    private static long DetectorFor(string operation)
    {
        return ComHostPolicy.DeadlineFor(ComOperationClasses.ClassOf(operation), null);
    }

    private static IReadOnlyList<string> ContractOperations()
    {
        return typeof(IOutlookSession).GetMethods(BindingFlags.Public | BindingFlags.Instance)
            .Select(m => m.Name)
            .OrderBy(n => n, StringComparer.Ordinal)
            .ToArray();
    }

    /// <summary>
    /// Every method of the contract outside the two sets has the ordinary deadline. Read from the interface, so a method that
    /// is added later is covered; and compared by value, because the class alone would still be right if the ordinary deadline
    /// itself were raised.
    /// </summary>
    [Fact]
    public void EveryToolOtherThanTheLongOnes_KeepsTheOrdinaryHangDetector()
    {
        HashSet<string> longClasses = new HashSet<string>(
            ComOperationClasses.HealthProbeOperations
                .Concat(ComOperationClasses.FreshnessSweepOperations),
            StringComparer.Ordinal);

        List<string> stretched = new List<string>();
        int ordinary = 0;

        foreach (string operation in ContractOperations())
        {
            if (longClasses.Contains(operation))
            {
                continue;
            }

            ordinary++;
            if (DetectorFor(operation) != ComOperationBudgets.OperationDeadlineMs)
            {
                stretched.Add($"{operation} -> {DetectorFor(operation)} ms ({ComOperationClasses.ClassOf(operation)})");
            }
        }

        Assert.True(
            stretched.Count == 0,
            $"these operations no longer reclaim a wedged Outlook in {ComOperationBudgets.OperationDeadlineMs} ms: "
            + string.Join(", ", stretched)
            + ". Every tool a user waits on keeps the ordinary hang detector - that is the entire reason the sweep "
            + "has a class of its own instead of a bigger shared number.");

        // The loop really went over the contract: sets that took in every method would leave nothing to check.
        Assert.True(
            ordinary >= ContractOperations().Count - longClasses.Count,
            "the ordinary-class count must account for every contract method outside the long classes");
        Assert.True(ordinary > 15, $"only {ordinary} contract operations were checked, which cannot be the whole contract");
    }

    /// <summary>The tools somebody waits for when Outlook hangs, by name, so that a change of the sets cannot take one along.</summary>
    [Theory]
    [InlineData(nameof(IOutlookSession.TryReadItem))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolder))]
    [InlineData(nameof(IOutlookSession.TryMoveItemToFolderId))]
    [InlineData(nameof(IOutlookSession.TryCreateNewDraft))]
    [InlineData(nameof(IOutlookSession.TryCreateDerivedDraft))]
    [InlineData(nameof(IOutlookSession.TryUpdateDraft))]
    [InlineData(nameof(IOutlookSession.TryDiscardDraft))]
    [InlineData(nameof(IOutlookSession.TrySendDraft))]
    [InlineData(nameof(IOutlookSession.ListFolders))]
    [InlineData(nameof(IOutlookSession.GetAccounts))]
    [InlineData(nameof(IOutlookSession.TrySaveAttachment))]
    public void AQuickTool_IsNeverDispatchedOnTheSweepsDetector(string operation)
    {
        Assert.Equal(ComHostOperationClass.Operation, ComOperationClasses.ClassOf(operation));
        Assert.Equal(ComOperationBudgets.OperationDeadlineMs, (int)DetectorFor(operation));

        // As an inequality too, so that the message says what was lost.
        Assert.True(
            DetectorFor(operation) < ComOperationBudgets.FreshnessSweepDeadlineMs,
            $"{operation} must not wait the freshness class's {ComOperationBudgets.FreshnessSweepDeadlineMs} ms before a "
            + "wedged Outlook is reclaimed");

        // Running out of it counts as a hang. Otherwise the tool would never fail fast.
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComOperationClasses.ClassOf(operation), null));
    }

    /// <summary>
    /// The check of recent mail and <c>thread</c>'s walk share one budget (<c>MailService.SweepBudgetMs</c>), so they share the
    /// deadline it is judged by.
    /// </summary>
    [Fact]
    public void TheSweepAndTheThreadWalk_AreTheFreshnessClass()
    {
        Assert.Equal(
            ComHostOperationClass.FreshnessSweep,
            ComOperationClasses.ClassOf(nameof(IOutlookSession.SweepFoldersNewerThan)));
        Assert.Equal(
            ComHostOperationClass.FreshnessSweep,
            ComOperationClasses.ClassOf(nameof(IOutlookSession.TryGetConversationItems)));

        Assert.Equal(MailService.SweepBudgetMs, MailService.ThreadWalkBudgetMs);

        // When either runs out of its own budget, Outlook does not count as hanging.
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComOperationClasses.ClassOf(nameof(IOutlookSession.SweepFoldersNewerThan)), MailService.SweepBudgetMs));
        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComOperationClasses.ClassOf(nameof(IOutlookSession.TryGetConversationItems)), MailService.ThreadWalkBudgetMs));

        // Without a budget of its own such a call still finds a hang.
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.FreshnessSweep, null));
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(
            ComHostOperationClass.FreshnessSweep, ComOperationBudgets.FreshnessSweepDeadlineMs));
    }

    /// <summary>The same budget gets opposite answers in the two classes. This fails when the classes are judged by one number.</summary>
    [Fact]
    public void TheUnresponsivenessThreshold_DistinguishesTheClasses()
    {
        const int budget = ComOperationBudgets.FreshnessSweepBudgetMs;

        Assert.False(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.FreshnessSweep, budget));
        Assert.True(ComHostPolicy.TimeoutIndicatesUnresponsiveness(ComHostOperationClass.Operation, budget));

        // With equal deadlines the classes would mean nothing, and the tests about which class a call has would still pass.
        Assert.NotEqual(
            ComHostPolicy.DeadlineFor(ComHostOperationClass.Operation, null),
            ComHostPolicy.DeadlineFor(ComHostOperationClass.FreshnessSweep, null));

        // Every class has a deadline of its own.
        long[] deadlines = Enum.GetValues<ComHostOperationClass>()
            .Select(c => ComHostPolicy.DeadlineFor(c, null))
            .ToArray();
        Assert.Equal(deadlines.Length, deadlines.Distinct().Count());
    }

    /// <summary>
    /// The budgets of the check, from the inside out, as inequalities. An inner budget equal to the outer one never gives a
    /// partial answer: the walk stops only when its time is over and then still has to hand over its answer, while the watchdog
    /// ends it at that same moment. A budget equal to the deadline of its class counts as a hang.
    /// </summary>
    [Fact]
    public void TheFreshnessLadder_IsOrderedAndDerived()
    {
        Assert.True(
            MailService.SweepWorkBudgetMs < MailService.SweepBudgetMs,
            $"the sweep's inner budget ({MailService.SweepWorkBudgetMs} ms) must be strictly inside the gateway budget it "
            + $"runs under ({MailService.SweepBudgetMs} ms), or a long sweep is a timeout and a host kill rather than a "
            + "partial answer");
        Assert.True(
            MailService.SweepBudgetMs < ComOperationBudgets.FreshnessSweepDeadlineMs,
            $"the sweep's declared budget ({MailService.SweepBudgetMs} ms) must be strictly inside its class deadline "
            + $"({ComOperationBudgets.FreshnessSweepDeadlineMs} ms); at or above it, every ordinary slow sweep counts "
            + "toward the circuit breaker");
        Assert.True(
            ComOperationBudgets.OperationDeadlineMs < ComOperationBudgets.FreshnessSweepDeadlineMs,
            $"the freshness class ({ComOperationBudgets.FreshnessSweepDeadlineMs} ms) exists precisely because it is "
            + $"longer than the ordinary operation deadline ({ComOperationBudgets.OperationDeadlineMs} ms); equal or "
            + "shorter means the class buys nothing and should not exist");

        // Worked out from each other, not written twice: the way back is kept out of the outer budget.
        Assert.True(ComOperationBudgets.ResultReturnHeadroomMs > 0);
        Assert.Equal(
            MailService.SweepBudgetMs - ComOperationBudgets.ResultReturnHeadroomMs,
            MailService.SweepWorkBudgetMs);
        Assert.Equal(ComOperationBudgets.FreshnessSweepBudgetMs, MailService.SweepBudgetMs);
        Assert.Equal(ComOperationBudgets.FreshnessSweepWorkBudgetMs, MailService.SweepWorkBudgetMs);
        Assert.True(ComOperationBudgets.ResultReturnHeadroomMs > 0, "the return-trip headroom is the whole mechanism");

        // ComOperationBudgets does not refer to MailService, so it has this deadline as a plain number. Here it is held to what it
        // is made of: one whole search and the way back.
        Assert.Equal(
            MailService.SearchBudgetMs + ComOperationBudgets.ResultReturnHeadroomMs,
            ComOperationBudgets.FreshnessSweepDeadlineMs);
    }

    /// <summary>The health probe has the shortest deadline of all: there, running out of it is the answer.</summary>
    [Fact]
    public void TheHealthProbe_KeepsTheShortestDetector()
    {
        Assert.Equal(
            ComHostOperationClass.HealthProbe,
            ComOperationClasses.ClassOf(nameof(IOutlookSession.GetProfileName)));
        Assert.Equal(
            ComOperationBudgets.HealthProbeDeadlineMs,
            (int)DetectorFor(nameof(IOutlookSession.GetProfileName)));
        Assert.True(ComOperationBudgets.HealthProbeDeadlineMs < ComOperationBudgets.OperationDeadlineMs);
    }

    /// <summary>A name that stands in no class gets the ordinary deadline, so that a new method cannot take ten minutes unseen.</summary>
    [Theory]
    [InlineData("SomeMethodAddedLater")]
    [InlineData("")]
    [InlineData(null)]
    public void AnOperationNobodyClassified_GetsTheOrdinaryDetector(string? operation)
    {
        Assert.Equal(ComHostOperationClass.Operation, ComOperationClasses.ClassOf(operation));
        Assert.Equal(
            ComOperationBudgets.OperationDeadlineMs,
            (int)ComHostPolicy.DeadlineFor(ComOperationClasses.ClassOf(operation), null));
    }

    /// <summary>The two sets share no name, are not empty, and every name in them is a method of the contract.</summary>
    [Fact]
    public void TheClassTable_NamesOnlyRealContractOperations_AndNeverTwice()
    {
        HashSet<string> contract = new HashSet<string>(ContractOperations(), StringComparer.Ordinal);

        string[][] sets =
        {
            ComOperationClasses.HealthProbeOperations.ToArray(),
            ComOperationClasses.FreshnessSweepOperations.ToArray(),
        };

        foreach (string[] set in sets)
        {
            Assert.NotEmpty(set);
            Assert.Empty(set.Except(contract, StringComparer.Ordinal));
        }

        int named = sets.Sum(s => s.Length);
        int distinct = sets.SelectMany(s => s).Distinct(StringComparer.Ordinal).Count();
        Assert.Equal(named, distinct);
    }
}
