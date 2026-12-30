using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The index can hold one attachment twice, and a search shows it once: two rows of one mail, and a row that stayed behind under an id its mail
/// no longer has (<see cref="AttachmentRows"/>).
/// </summary>
public sealed class AttachmentRowsTests
{
    private const string Sent = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($deadbeef)/0/Sent Items/";

    private static readonly DateTime Received = new(2026, 12, 29, 12, 0, 0, DateTimeKind.Utc);

    [Fact]
    public void TwoRowsOfOneMailsAttachment_AreOneHit()
    {
        IReadOnlyDictionary<string, object?>[] rows = { Mail(1), File(1, 5), File(1, 9), File(1, 13, name: "other.pdf"), File(1, 17, size: 301) };

        IReadOnlyList<IndexHit> hits = Search(rows, out List<string> asked);

        Assert.Equal(new[] { Url(1), Url(1, 5), Url(1, 13, "other.pdf"), Url(1, 17) }, hits.Select(h => h.ItemUrl));
        Assert.Single(asked);
    }

    [Fact]
    public void ARowThatStayedBehindUnderAnIdItsMailNoLongerHas_IsNoSecondHit()
    {
        IReadOnlyDictionary<string, object?>[] rows = { File(1, 5), Mail(2), File(2, 5) };

        IReadOnlyList<IndexHit> hits = Search(rows, out List<string> asked);

        Assert.Equal(new[] { Url(2), Url(2, 5) }, hits.Select(h => h.ItemUrl));
        Assert.Equal(3, asked.Count);
    }

    [Fact]
    public void AMailThatWasSentTwice_KeepsBothAttachments()
    {
        IReadOnlyDictionary<string, object?>[] rows = { Mail(1), File(1, 5), Mail(2), File(2, 5) };

        Assert.Equal(4, Search(rows, out _).Count);
    }

    [Fact]
    public void WhereTheIndexHasNeitherMail_BothRowsStay()
    {
        IReadOnlyDictionary<string, object?>[] rows = { File(1, 5), File(2, 5) };

        Assert.Equal(2, Search(rows, out _).Count);
    }

    /// <summary>The hits of a search the index answers with these rows. Asked for the row of one address, it answers with that one alone.</summary>
    private static IReadOnlyList<IndexHit> Search(IReadOnlyList<IReadOnlyDictionary<string, object?>> rows, out List<string> asked)
    {
        var client = new Index(rows);
        asked = client.Asked;
        return new IndexSearchService(client).Search(new IndexQuery { Scope = "mapi16://{S-1-5-21-1-2-3-1001}/alice@example.com($deadbeef)", Kinds = KindFilter.MessagesAndAttachments, Top = 25 }).Hits;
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

        internal List<string> Asked { get; } = new();

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            Asked.Add(sql);
            return sql.Contains("System.ItemUrl='", StringComparison.Ordinal)
                ? _rows.Where(r => sql.EndsWith("System.ItemUrl='" + r["System.ItemUrl"] + "'", StringComparison.Ordinal)).ToList()
                : _rows;
        }
    }
}
