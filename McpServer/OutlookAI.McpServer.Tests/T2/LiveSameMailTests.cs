// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How a search hit is found again in Outlook (<see cref="SameMail"/>). On Exchange Outlook does not take the id the index gives, and the hit's mail
/// is then looked up in its folder by time, size and sender. So for real mails the index and the folder's list must say the same second, size and
/// sender. Nothing is written, and only numbers are printed.
/// </summary>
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

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void WhatTheIndexSaysOfAMail_FindsThatMailInItsFolder_AndNoneAnHourAway()
    {
        int compared = 0;
        foreach (string store in _fixture.Settings.RequireIndexedStores())
        {
            int comparedHere = 0;
            var wrong = new List<string>();
            string storeId = _fixture.GetComStoreId(store);
            // Also items that never came in, such as the holidays of a calendar, which the index files under the time they were made.
            foreach (IndexHit hit in Rows(store, KindFilter.MailKindOnly, 40).Concat(Rows(store, KindFilter.MessagesOnly, 200).Where(h => !h.Kinds.Contains("email")).Take(40)))
            {
                // A data file takes the hit's own id, and the mail that opens by it is the one the folder has to give.
                ComOpenResult? itself = _fixture.Session.TryOpenItem(hit.EntryIdHex!, storeId, out string? refusedId);
                var watch = Stopwatch.StartNew();
                IReadOnlyList<ComMailCandidate> there = Mails(hit, storeId, 0, out string? error);
                long took = watch.ElapsedMilliseconds;
                ComMailCandidate? found = SameMail.Of(SameMail.MarksOf(hit), there);
                bool beside = Mails(hit, storeId, 1, out _).Concat(Mails(hit, storeId, -2, out _)).Any(m => m.EntryId == found?.EntryId);
                string says = string.Join(" | ",
                    string.Join(",", hit.Kinds) + " " + hit.DateReceivedUtc!.Value.ToString("ss.fff", CultureInfo.InvariantCulture),
                    itself == null ? "id refused: " + refusedId : "opens by its id",
                    there.Count + " in its folder in " + took + " ms, " + (found == null ? "none is certain" : "one is certain") + " " + error,
                    string.Join("; ", there.Select(m => "apart " + SecondsApart(hit.DateReceivedUtc, m.Marks.TimeUtc)?.ToString("F7", CultureInfo.InvariantCulture)
                        + " s, size " + hit.SizeBytes + "/" + m.Marks.SizeBytes
                        + ", name " + (hit.FromName == null ? "-" : m.Marks.SenderNames.Contains(hit.FromName, StringComparer.OrdinalIgnoreCase))
                        + ", address " + (hit.FromAddress == null ? "-" : m.Marks.SenderAddresses.Contains(hit.FromAddress, StringComparer.OrdinalIgnoreCase)))));
                _output.WriteLine(says);
                comparedHere++;

                // Of two mails made in one second, with one title and one size, none is taken.
                bool right = found == null ? there.Count > 1 : itself == null || string.Equals(itself.EntryId, found.EntryId, StringComparison.OrdinalIgnoreCase);
                if (beside || !right)
                {
                    wrong.Add(says);
                }
            }

            // On Exchange the index can be a change behind, and a mail of that moment is not found: one in ten at the most. The
            // index of a data file is at rest here.
            int allowed = LiveDraftChecks.IsExchangeStore(_fixture.Session, store) ? comparedHere / 10 : 0;
            Assert.True(
                wrong.Count <= allowed,
                wrong.Count + " of " + comparedHere + " mails were not found again, or another was: " + string.Join(Environment.NewLine, wrong));
            compared += comparedHere;

            string noMailHasIt = _fixture.GetComStoreId(store).Length > 0 && Rows(store, KindFilter.MailKindOnly, 1).FirstOrDefault()?.EntryIdHex is string id
                ? id.Substring(0, 40) + "E4FFFF7F" : string.Empty;
            if (noMailHasIt.Length > 0)
            {
                Assert.Null(_fixture.Session.TryOpenItem(noMailHasIt, storeId, out string? unknown));
                _output.WriteLine("an id of this store that no mail has: " + unknown);
            }
        }

        Assert.True(compared > 0, "the index gave no mail to compare");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "GeneratedPopulation")]
    [Trait("Writes", "Nothing")]
    public void AnAttachmentsMail_IsInTheIndexUnderItsOwnAddress()
    {
        var took = new List<long>();
        foreach (string store in _fixture.Settings.RequireIndexedStores())
        {
            foreach (IndexHit attachment in Rows(store, KindFilter.MessagesAndAttachments, 20, h => h.IsAttachmentHit))
            {
                var watch = Stopwatch.StartNew();
                IndexHit? mail = _fixture.Service.FindItem(attachment.StorePrefix!, attachment.ParentItemUrl!);
                took.Add(watch.ElapsedMilliseconds);
                Assert.NotNull(mail);
                Assert.False(mail!.IsAttachmentHit);
                Assert.Equal((attachment.ParentItemUrl, attachment.EntryIdHex), (mail.ItemUrl, mail.EntryIdHex));
                _output.WriteLine("attachment to its mail: " + SecondsApart(attachment.DateReceivedUtc, mail.DateReceivedUtc)?.ToString("F7", CultureInfo.InvariantCulture)
                    + " s apart, " + took[^1] + " ms");
            }
        }

        Assert.True(took.Count > 0, "the index gave no attachment");
        _output.WriteLine($"{took.Count} looked up, {took.Average():F0} ms on average, {took.Max()} ms at most");
    }

    private static double? SecondsApart(DateTime? indexUtc, DateTime? outlookUtc) => (outlookUtc - indexUtc)?.TotalSeconds;

    private IReadOnlyList<IndexHit> Rows(string store, KindFilter kinds, int top, Func<IndexHit, bool>? admits = null) =>
        _fixture.Service.Search(new IndexQuery { Scope = _fixture.GetScope(store).StorePrefix, Kinds = kinds, Admits = admits, Top = top }).Hits
            .Where(h => h.EntryIdHex != null && h.StoreType != 1 && h.DateReceivedUtc != null && !LiveOutlookTestMailer.CarriesSubjectTag(h.Subject)).ToList();

    /// <summary>The mails in a hit's folder that can be its mail, or could if it had come in so many hours later.</summary>
    private IReadOnlyList<ComMailCandidate> Mails(IndexHit hit, string storeId, int hours, out string? error)
    {
        ComMailMarks marks = SameMail.MarksOf(hit);
        return _fixture.Session.FindMails(
            hit.StoreDisplayName!, storeId, hit.FolderSegments,
            new ComMailMarks(marks.Subject, marks.TimeUtc!.Value.AddHours(hours), marks.SizeBytes, marks.SenderNames, marks.SenderAddresses), out error);
    }
}
