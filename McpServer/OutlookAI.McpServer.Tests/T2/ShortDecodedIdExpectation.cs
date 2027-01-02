// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>The kind of store an id decoded from the search index is tried on.</summary>
public enum DecodedIdStoreFormat
{
    /// <summary>The store's type could not be read, so nothing is expected. The zero value.</summary>
    Unknown = 0,

    /// <summary>
    /// An Exchange mailbox with a copy on this machine, one's own or shared. Outlook gives its items ids of 70 bytes.
    /// </summary>
    CachedExchange = 1,

    /// <summary>
    /// A data file (<c>OlExchangeStoreType.olNotExchange</c>), whose items have that id of 24 bytes as their own.
    /// </summary>
    Pst = 2,

    /// <summary>An Exchange mailbox without a copy on this machine. The local index does not hold it.</summary>
    OnlineExchange = 3,
}

/// <summary>What <c>Namespace.GetItemFromID</c> is expected to do with the id of 24 bytes.</summary>
public enum DecodedIdOutcome
{
    /// <summary>Nothing is expected: the store's kind is unknown, or the local index does not hold it.</summary>
    NotApplicable = 0,

    /// <summary>Refuses it, with <see cref="ShortDecodedIdExpectation.InvalidEntryIdHResult"/>.</summary>
    RejectedAsAnInvalidEntryId = 1,

    /// <summary>Opens it, and as the item itself: the decoded id is the item's own.</summary>
    OpensAsTheItemItself = 2,
}

/// <summary>
/// What Outlook does with the entry id of 24 bytes that stands in a mail's address in the search index. It depends on the store, so
/// <c>LiveDecodeVerifyTests</c> has a test for each kind.
/// <para>
/// In a data file that id is the format of the items' own ids (flags, the store's record key, the node id:
/// <c>Mapi/EntryIdCodec.cs</c>), and it opens the item. In an Exchange mailbox with a copy on this machine Outlook gives ids of 70
/// bytes, and <c>GetItemFromID</c> refuses the short one with 0x80040107.
/// </para>
/// </summary>
public static class ShortDecodedIdExpectation
{
    /// <summary>The error a mailbox on Exchange gives, as the error's text carries it.</summary>
    public const string InvalidEntryIdHResult = "80040107";

    /// <summary>The kind of store, from what <c>OutlookComSession.GetStoreDetails</c> reports.</summary>
    /// <param name="exchangeStoreType"><c>Store.ExchangeStoreType</c>; null when it could not be read.</param>
    /// <param name="isCachedExchange"><c>Store.IsCachedExchange</c>; null when it could not be read.</param>
    public static DecodedIdStoreFormat FormatOf(int? exchangeStoreType, bool? isCachedExchange)
    {
        if (exchangeStoreType == StoreTypes.NotExchange)
        {
            return DecodedIdStoreFormat.Pst;
        }

        if (exchangeStoreType == null || isCachedExchange == null)
        {
            return DecodedIdStoreFormat.Unknown;
        }

        return isCachedExchange.Value ? DecodedIdStoreFormat.CachedExchange : DecodedIdStoreFormat.OnlineExchange;
    }

    /// <summary>What the decoded id must do on a store of <paramref name="format"/>.</summary>
    public static DecodedIdOutcome ExpectedOutcome(DecodedIdStoreFormat format)
    {
        return format switch
        {
            DecodedIdStoreFormat.CachedExchange => DecodedIdOutcome.RejectedAsAnInvalidEntryId,
            DecodedIdStoreFormat.Pst => DecodedIdOutcome.OpensAsTheItemItself,
            _ => DecodedIdOutcome.NotApplicable,
        };
    }
}
