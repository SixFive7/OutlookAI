using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>By what a search hit is known again in Outlook: what the index and Outlook both say of one mail.</summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveSameMailTests
{
    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSameMailTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// Numbers only: how far the index's time, size and sender are from Outlook's for the same mail, whether a key of the
    /// mail's row is the number in the index address, and how far an attachment's own time is from its mail's.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void WhatTheIndexAndOutlookBothSayOfAMail()
    {
        int mails = 0;
        foreach (string store in _fixture.Settings.RequireIndexedStores())
        {
            string scope = _fixture.GetScope(store).StorePrefix;
            IReadOnlyList<IndexHit> rows = Rows(scope, KindFilter.MailKindOnly, 60);
            IReadOnlyList<IndexHit> attachments = Rows(scope, KindFilter.AttachmentsOnly, 40);
            _output.WriteLine($"== store {Array.IndexOf(_fixture.Settings.RequireIndexedStores().ToArray(), store)}: {rows.Count} mails, {attachments.Count} attachments");
            string storeId = _fixture.GetComStoreId(store);
            mails += Compare(store, storeId, rows, "mail");
            _ = Compare(store, storeId, attachments, "attachment");

            IndexHit? any = rows.FirstOrDefault(h => h.EntryIdHex != null);
            if (any != null)
            {
                string unknown = any.EntryIdHex!.Substring(0, 40) + "E4FFFF7F";
                _ = _fixture.Session.TryOpenItem(unknown, storeId, out string? error);
                _output.WriteLine("an id of this store that no mail has: " + error);
            }
        }

        Assert.True(mails > 0, "the index gave no mail to compare");
    }

    private IReadOnlyList<IndexHit> Rows(string scope, KindFilter kinds, int top) =>
        _fixture.Service.Search(new IndexQuery { Scope = scope, Kinds = kinds, Top = top }).Hits
            .Where(h => h.EntryIdHex != null && h.StoreType != 1).ToList();

    private int Compare(string store, string storeId, IReadOnlyList<IndexHit> rows, string what)
    {
        int found = 0;
        var apart = new List<double>();
        foreach (IndexHit hit in rows)
        {
            ComOpenResult? opened = _fixture.Session.TryOpenItem(hit.EntryIdHex!, storeId, out string? error);
            string way = "id";
            var locating = Stopwatch.StartNew();
            if (opened == null)
            {
                opened = HitLocator.Locate(_fixture.Session, hit, hit.IsAttachmentHit ? 120 : 5).Located;
                way = "probe " + locating.ElapsedMilliseconds.ToString(CultureInfo.InvariantCulture) + " ms after " + error;
            }

            if (opened == null)
            {
                _output.WriteLine(what + ": not found, " + way);
                continue;
            }

            MailFacts mail = LiveOutlookTestMailer.ReadMailFacts(store, new[] { opened.EntryId })[0];
            found++;
            double? toDelivery = Seconds(hit.DateReceivedUtc, mail.DeliveredUtc);
            if (toDelivery.HasValue)
            {
                apart.Add(Math.Abs(toDelivery.Value));
            }

            _output.WriteLine(string.Join(" | ",
                what + " " + way,
                "nid " + hit.EntryIdHex!.Substring(40),
                "keys " + mail.ItemKeys,
                "table " + mail.TableKeys,
                "index-delivery s " + Text(toDelivery),
                "index-received s " + Text(Seconds(hit.DateReceivedUtc, ComDateValue.FromItemValue(mail.ReceivedWall))),
                "index-created s " + Text(Seconds(hit.DateReceivedUtc, ComDateValue.FromItemValue(mail.CreatedWall))),
                "index fraction " + hit.DateReceivedUtc?.ToString("fffffff", CultureInfo.InvariantCulture),
                "size " + hit.SizeBytes + " / " + mail.Size,
                "same sender name " + string.Equals(hit.FromName, mail.SenderName, StringComparison.Ordinal),
                "sender in index " + (hit.FromName != null) + "/" + (hit.FromAddress != null),
                "accessor ms " + mail.AccessorMs.ToString("F2", CultureInfo.InvariantCulture)));
        }

        _output.WriteLine($"-- {what}: {found} of {rows.Count} found; index to delivery time: "
            + (apart.Count == 0 ? "none" : $"max {apart.Max():F7} s, within 0.001 s {apart.Count(a => a <= 0.001)}, within 1 s {apart.Count(a => a <= 1)}, of {apart.Count}"));
        return found;
    }

    private static double? Seconds(DateTime? index, DateTime? outlook) =>
        index.HasValue && outlook.HasValue ? (index.Value - outlook.Value).TotalSeconds : null;

    private static string Text(double? seconds) => seconds?.ToString("F7", CultureInfo.InvariantCulture) ?? "-";
}
