// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The index gives a short, 24-byte id of a mail. On a cached Exchange mailbox Outlook refuses it, and on a data file (PST) it
/// is the mail's own id and opens it. Which of the two goes for which store is decided in one place, held here. The live tests
/// try it on a store of each kind, and their traits send each to a machine that has one.
/// </summary>
public sealed class ShortDecodedIdExpectationTests
{
    [Theory]
    [InlineData(3, false, DecodedIdStoreFormat.Pst)]
    [InlineData(3, null, DecodedIdStoreFormat.Pst)]
    [InlineData(0, true, DecodedIdStoreFormat.CachedExchange)]
    [InlineData(1, true, DecodedIdStoreFormat.CachedExchange)]
    [InlineData(2, true, DecodedIdStoreFormat.CachedExchange)]
    [InlineData(0, false, DecodedIdStoreFormat.OnlineExchange)]
    [InlineData(null, true, DecodedIdStoreFormat.Unknown)]
    [InlineData(0, null, DecodedIdStoreFormat.Unknown)]
    [InlineData(null, null, DecodedIdStoreFormat.Unknown)]
    public void TheStoreFormat_IsReadFromTheStoreTypeAndTheCachedFlag(int? exchangeStoreType, bool? isCachedExchange, DecodedIdStoreFormat expected)
    {
        Assert.Equal(expected, ShortDecodedIdExpectation.FormatOf(exchangeStoreType, isCachedExchange));
    }

    [Theory]
    [InlineData(DecodedIdStoreFormat.CachedExchange, DecodedIdOutcome.RejectedAsAnInvalidEntryId)]
    [InlineData(DecodedIdStoreFormat.Pst, DecodedIdOutcome.OpensAsTheItemItself)]
    [InlineData(DecodedIdStoreFormat.OnlineExchange, DecodedIdOutcome.NotApplicable)]
    [InlineData(DecodedIdStoreFormat.Unknown, DecodedIdOutcome.NotApplicable)]
    public void EachFormat_HasExactlyOneExpectedOutcome(DecodedIdStoreFormat format, DecodedIdOutcome expected)
    {
        Assert.Equal(expected, ShortDecodedIdExpectation.ExpectedOutcome(format));
    }

    [Fact]
    public void TheRejectionIsTheInvalidEntryIdHResult()
    {
        // MAPI_E_INVALID_ENTRYID, with which a cached Exchange mailbox refuses the short id (McpServer/README.md).
        Assert.Equal("80040107", ShortDecodedIdExpectation.InvalidEntryIdHResult);
        Assert.Equal(3, StoreTypes.NotExchange);
    }

    [Fact]
    public void TheCachedExchangeHalf_RunsOnlyWhereThereIsCachedExchange()
    {
        // Without these two the guests' filter would select the test, and it fails on every guest: they have data files only.
        List<string> requires = Requires(nameof(LiveDecodeVerifyTests.ShortDecodedId_IsRejectedByGetItemFromID_DiscoveryRecorded));

        Assert.Contains(LiveRunFilters.CachedExchange, requires);
        Assert.Contains(LiveRunFilters.CachedExchange, LiveRunFilters.ExchangeOnlyCapabilities);
    }

    [Fact]
    public void ThePstHalf_Exists_AndTheGuestFilterSelectsIt()
    {
        // The guests have data files, so this half has to run there.
        List<string> requires = Requires(nameof(LiveDecodeVerifyTests.ShortDecodedId_OpensAsTheItemItself_OnAPstStore));

        Assert.Contains(LiveRunFilters.SearchIndex, requires);
        Assert.DoesNotContain(requires, LiveRunFilters.ExchangeOnlyCapabilities.Contains);
    }

    private static List<string> Requires(string method)
    {
        MethodInfo test = typeof(LiveDecodeVerifyTests).GetMethod(method)
            ?? throw new InvalidOperationException(method + " is gone - this pin proves nothing.");
        return test.GetCustomAttributesData()
            .Where(a => a.AttributeType == typeof(TraitAttribute) && a.ConstructorArguments.Count == 2)
            .Where(a => string.Equals(a.ConstructorArguments[0].Value as string, "Requires", StringComparison.Ordinal))
            .Select(a => (string)a.ConstructorArguments[1].Value!)
            .ToList();
    }
}
