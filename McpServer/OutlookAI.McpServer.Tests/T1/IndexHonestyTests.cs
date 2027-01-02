// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What outlook_health says of the index. Somebody opens it to find out why searches are slow or miss mail, so it must not
/// call an index current that it knows nothing of.
/// <para>
/// An index without a single mail and one that could not be read both give no newest mail and no age. They are told apart,
/// and neither is "current". A store that Outlook has open and the index has never seen is found by comparing the two lists
/// and asking the index about what the comparison leaves.
/// </para>
/// <para>Both decisions are tested here without an index. Whether the index answers that question rightly is for the live tests.</para>
/// </summary>
public sealed class IndexHonestyTests
{
    private static readonly DateTime FrontierUtc = new(2026, 08, 18, 07, 20, 09, DateTimeKind.Utc);

    // ------------------------------------------------ one missing value, three states

    [Fact]
    public void AnIndexWithNoMailAtAll_IsNotCurrent_AndIsNotUnavailableEither()
    {
        // The index answers and holds no mail. That is no lag and no failure, but it can answer no search.
        Assert.Equal(MailService.IndexCurrency.NoMailAtAll, MailService.ClassifyIndexCurrency("OleDb", null));
    }

    [Fact]
    public void AMeasuredFrontier_IsMeasured_HoweverOldItIs()
    {
        Assert.Equal(MailService.IndexCurrency.Measured, MailService.ClassifyIndexCurrency("OleDb", FrontierUtc));
        Assert.Equal(
            MailService.IndexCurrency.Measured,
            MailService.ClassifyIndexCurrency("AdodbCom", FrontierUtc.AddYears(-3)));
    }

    [Fact]
    public void AnUnreachableIndex_EstablishesNothing_AndIsNeverCalledEmpty()
    {
        // The same missing value as with an empty index. "The index holds no mail" would be said of an index nobody could read.
        Assert.Equal(
            MailService.IndexCurrency.Unavailable,
            MailService.ClassifyIndexCurrency("unavailable: COMException", null));
        Assert.Equal(
            MailService.IndexCurrency.Unavailable,
            MailService.ClassifyIndexCurrency("unavailable: InvalidOperationException", FrontierUtc));
    }

    // ------------------------------------------------ stores that Outlook has and the index does not

    [Fact]
    public void AStoreOutlookHasAndTheIndexDoesNot_IsNamed()
    {
        IReadOnlyList<string> missing = MailService.StoresMissingFromIndex(
            new[] { "maintainer@personal.invalid", "Archive Old.pst" },
            new[] { "maintainer@personal.invalid" },
            store => store == "Archive Old.pst" ? false : true);

        Assert.Equal(new[] { "Archive Old.pst" }, missing);
    }

    [Fact]
    public void AStoreTheProbeCouldNotSettle_IsNotReportedEitherWay()
    {
        // The time ran out, or the index stopped answering. "Not known" must not become "not indexed", because that reports a
        // problem.
        Assert.Empty(MailService.StoresMissingFromIndex(
            new[] { "Archive Old.pst" }, Array.Empty<string>(), _ => null));
    }

    [Fact]
    public void AbsenceFromTheCatalog_IsNeverEvidenceOnItsOwn()
    {
        // The list comes from a sample of 2000 rows in no order, which misses small stores, and another person's mailbox is indexed
        // under the account it is opened through and never under its own name. The names alone would report every shared mailbox as
        // not indexed.
        Assert.Empty(MailService.StoresMissingFromIndex(
            new[] { "Shared Mailbox", "Tiny.pst" },
            Array.Empty<string>(),
            _ => true));
    }

    [Fact]
    public void KnownStores_AreMatchedCaseInsensitively_AndAreNeverProbedTwice()
    {
        List<string> probed = new();
        IReadOnlyList<string> missing = MailService.StoresMissingFromIndex(
            new[] { "MAINTAINER@PERSONAL.INVALID", "Archive.pst", "archive.pst" },
            new[] { "maintainer@personal.invalid" },
            store =>
            {
                probed.Add(store);
                return false;
            });

        Assert.Equal(new[] { "Archive.pst" }, missing);
        Assert.Equal(new[] { "Archive.pst" }, probed);
    }

    [Fact]
    public void NoComStoreList_MakesNoClaimAtAll()
    {
        // Outlook did not run or did not answer. Half a list would make up missing stores.
        Assert.Empty(MailService.StoresMissingFromIndex(null, new[] { "maintainer@personal.invalid" }, _ => false));
        Assert.Empty(MailService.StoresMissingFromIndex(Array.Empty<string>(), null, _ => false));
    }
}
