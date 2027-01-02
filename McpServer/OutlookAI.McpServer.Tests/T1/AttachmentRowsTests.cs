// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The index can hold one attachment of a mail twice, and a search shows it once (<see cref="AttachmentRows"/>).</summary>
[Trait("TimeZone", "Machine")]
public sealed class AttachmentRowsTests
{
    private const string Sent = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($deadbeef)/0/Sent Items/";

    private static readonly DateTime Received = new(2026, 12, 29, 12, 0, 0, DateTimeKind.Utc);

    /// <summary>Exchange makes an attachment anew with another id and a few bytes more; 24 were seen.</summary>
    [Fact]
    public void TheRowOfAnAttachmentThatWasMadeAnew_IsNoSecondHit()
    {
        IReadOnlyList<IndexHit> hits = Search(Mail(1), File(1, 0xA5, size: 2100878), File(1, 0x25, size: 2100854));

        Assert.Equal(new[] { Url(1), Url(1, 0xA5) }, hits.Select(h => h.ItemUrl));
    }

    [Fact]
    public void OtherFilesOfTheMail_StayHits()
    {
        IReadOnlyList<IndexHit> hits = Search(Mail(1), File(1, 5), File(1, 9, name: "other.pdf"), File(1, 13, size: 5000));

        Assert.Equal(new[] { Url(1), Url(1, 5), Url(1, 9, "other.pdf"), Url(1, 13) }, hits.Select(h => h.ItemUrl));
    }

    /// <summary>One that is left out beside the first does not hide another that is as large as neither.</summary>
    [Fact]
    public void ARowIsLeftOut_OnlyBesideOneThatIsShown()
    {
        IReadOnlyList<IndexHit> hits = Search(Mail(1), File(1, 5, size: 300), File(1, 9, size: 1200), File(1, 13, size: 2100));

        Assert.Equal(new[] { Url(1), Url(1, 5), Url(1, 13) }, hits.Select(h => h.ItemUrl));
    }

    [Fact]
    public void TheSameFileInAnotherMail_StaysAHit()
    {
        Assert.Equal(4, Search(Mail(1), File(1, 5), Mail(2), File(2, 5)).Count);
    }

    private static IReadOnlyList<IndexHit> Search(params IReadOnlyDictionary<string, object?>[] rows)
    {
        IndexQuery query = new() { Scope = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($deadbeef)", Kinds = KindFilter.MessagesAndAttachments, Top = 25 };
        return new IndexSearchService(new Index(rows)).Search(query).Hits;
    }

    private static string Url(byte mail) => Sent + EntryIdCodec.EncodeBytes(Enumerable.Repeat((byte)0, 4).Concat(Enumerable.Repeat((byte)0xAB, 16)).Concat(new byte[] { mail, 0, 0, 0 }).ToArray());

    private static string Url(byte mail, byte own, string name = "scan.pdf") => Url(mail) + "/at=" + EntryIdCodec.EncodeBytes(new byte[] { own, 0, 0, 0 }) + ":" + name;

    private static Dictionary<string, object?> Mail(byte mail) => Row(Url(mail), "The scan", 900);

    private static Dictionary<string, object?> File(byte mail, byte own, string name = "scan.pdf", long size = 300) => Row(Url(mail, own, name), name + " (The scan)", size);

    private static Dictionary<string, object?> Row(string url, string subject, long size) => new(StringComparer.OrdinalIgnoreCase)
    {
        ["System.ItemUrl"] = url,
        ["System.Kind"] = new[] { url.Contains("/at=", StringComparison.Ordinal) ? "document" : "email" },
        ["System.Subject"] = subject,
        ["System.Message.DateReceived"] = Received,
        ["System.Size"] = size,
    };

    private sealed class Index : IIndexClient
    {
        private readonly IReadOnlyList<IReadOnlyDictionary<string, object?>> _rows;

        internal Index(IReadOnlyList<IReadOnlyDictionary<string, object?>> rows) => _rows = rows;

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null) => _rows;
    }
}
