using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// By what a search hit is known again in Outlook (<see cref="SameMail"/>): of real mails the index and the list of their folder say the same
/// second, size and sender, so that a hit whose id Outlook does not take, as on Exchange, still finds its own mail and no other. Nothing is written, and only
/// numbers are printed.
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
        int compared = 0, cutOff = 0, raised = 0;
        var wrong = new List<string>();
        foreach (string store in _fixture.Settings.RequireIndexedStores())
        {
            string storeId = _fixture.GetComStoreId(store);
            // And of items that never came in, such as the holidays of a calendar, which the index files under the time they were made.
            foreach (IndexHit hit in Rows(store, KindFilter.MailKindOnly, 40).Concat(Rows(store, KindFilter.MessagesOnly, 200).Where(h => !h.Kinds.Contains("email")).Take(40)))
            {
                // A data file takes the hit's own id: the mail it opens is the one the folder has to give.
                ComOpenResult? itself = _fixture.Session.TryOpenItem(hit.EntryIdHex!, storeId, out string? refusedId);
                var watch = Stopwatch.StartNew();
                IReadOnlyList<ComMailCandidate> there = Mails(hit, storeId, 0, out string? error);
                long took = watch.ElapsedMilliseconds;
                ComMailCandidate? found = SameMail.Of(SameMail.MarksOf(hit), there);
                bool beside = Mails(hit, storeId, 1, out _).Concat(Mails(hit, storeId, -2, out _)).Any(m => m.EntryId == found?.EntryId);

                // Found by its title alone, so that this says how the two times differ also where they are not of one second.
                DateTime index = hit.DateReceivedUtc!.Value;
                DateTime? outlook = Mails(hit, storeId, null, out _).Where(m => m.Marks.SizeBytes == hit.SizeBytes).Select(m => m.Marks.TimeUtc)
                    .OrderBy(utc => Math.Abs(SecondsApart(index, utc) ?? double.MaxValue)).FirstOrDefault();
                cutOff += outlook > index ? 1 : 0;
                raised += outlook < index ? 1 : 0;
                string says = string.Join(" | ",
                    string.Join(",", hit.Kinds) + " index " + index.ToString("mm:ss.fff", CultureInfo.InvariantCulture) + ", Outlook " + outlook?.ToString("mm:ss.fff", CultureInfo.InvariantCulture),
                    itself == null ? "id refused: " + refusedId : "opens by its id",
                    there.Count + " in its folder in " + took + " ms, " + (found == null ? "none is certain" : "one is certain") + " " + error,
                    string.Join("; ", there.Select(m => "apart " + SecondsApart(hit.DateReceivedUtc, m.Marks.TimeUtc)?.ToString("F7", CultureInfo.InvariantCulture)
                        + " s, size " + hit.SizeBytes + "/" + m.Marks.SizeBytes
                        + ", name " + (hit.FromName == null ? "-" : m.Marks.SenderNames.Contains(hit.FromName, StringComparer.OrdinalIgnoreCase))
                        + ", address " + (hit.FromAddress == null ? "-" : m.Marks.SenderAddresses.Contains(hit.FromAddress, StringComparer.OrdinalIgnoreCase)))));
                _output.WriteLine(says);
                compared++;

                // Of two made in one second, with one title and one size, none is taken.
                bool right = found == null ? there.Count > 1 : itself == null || string.Equals(itself.EntryId, found.EntryId, StringComparison.OrdinalIgnoreCase);
                if (beside || !right)
                {
                    wrong.Add(says);
                }
            }

            string noMailHasIt = _fixture.GetComStoreId(store).Length > 0 && Rows(store, KindFilter.MailKindOnly, 1).FirstOrDefault()?.EntryIdHex is string id
                ? id.Substring(0, 40) + "E4FFFF7F" : string.Empty;
            if (noMailHasIt.Length > 0)
            {
                Assert.Null(_fixture.Session.TryOpenItem(noMailHasIt, storeId, out string? unknown));
                _output.WriteLine("an id of this store that no mail has: " + unknown);
            }
        }

        _output.WriteLine($"{compared} compared: the index's time is before Outlook's of {cutOff}, after it of {raised}, and the same of the others");

        // On Exchange the index can be a change behind, and a mail of that moment is refused then: one in ten at the most, as elsewhere here.
        Assert.True(compared > 0, "the index gave no mail to compare");
        Assert.True(wrong.Count <= compared / 10, wrong.Count + " of " + compared + " mails were not found again, or another was: " + string.Join(Environment.NewLine, wrong));
    }

    /// <summary>
    /// A date of Outlook's reaches .NET rounded to the thousandth of a second. A mail stored with finer parts, at 59.9996 s, would come as the next
    /// whole second, and the index has the second it was in.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void TheTimeAMailCameIn_IsStoredToTheThousandthOfASecond()
    {
        static bool IsFiner(DateTime? utc) => utc?.Ticks % TimeSpan.TicksPerMillisecond > 0;
        int mails = 0, finer = 0;
        foreach (string store in _fixture.Settings.RequireIndexedStores())
        {
            (string profile, byte[] storeId) = LiveOutlookTestMailer.ReadStoreAddress(store);
            List<ServerItem> items = MapiMailbox.Use(
                profile, storeId, LiveArtifactSweep.SweepsByRecordedMarkers(_fixture.Settings), forWriting: false, mailbox => mailbox.Read()).SelectMany(f => f.Items).ToList();
            List<DateTime?> cameIn = items.Select(i => i.CameInUtc).Where(utc => utc != null).ToList();
            List<DateTime?> made = items.Where(i => i.CameInUtc == null).Select(i => i.MadeUtc).Where(utc => utc != null).ToList();
            _output.WriteLine($"{cameIn.Count} that came in, {cameIn.Count(IsFiner)} of them stored finer than a thousandth and {cameIn.Count(utc => utc?.Millisecond > 0)} finer than a second; "
                + $"{made.Count} that never came in, by when they were made: {made.Count(IsFiner)} and {made.Count(utc => utc?.Millisecond > 0)}");
            mails += cameIn.Count;
            finer += cameIn.Count(IsFiner);
        }

        Assert.True(mails > 0, "no store holds a mail that came in");
        Assert.True(finer == 0, finer + " of " + mails + " mails are stored finer than a thousandth of a second");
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
            foreach (IndexHit attachment in Rows(store, KindFilter.AttachmentsOnly, 20).Where(h => h.IsAttachmentHit))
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

    /// <summary>How long after the index's time of a mail Outlook's own is.</summary>
    private static double? SecondsApart(DateTime? indexUtc, DateTime? outlookUtc) => (outlookUtc - indexUtc)?.TotalSeconds;

    private IReadOnlyList<IndexHit> Rows(string store, KindFilter kinds, int top) =>
        _fixture.Service.Search(new IndexQuery { Scope = _fixture.GetScope(store).StorePrefix, Kinds = kinds, Top = top }).Hits
            .Where(h => h.EntryIdHex != null && h.StoreType != 1 && h.DateReceivedUtc != null && !LiveOutlookTestMailer.CarriesSubjectTag(h.Subject)).ToList();

    /// <summary>The mails in a hit's folder that can be its mail, or could if it had come in so many hours later; null hours for any time.</summary>
    private IReadOnlyList<ComMailCandidate> Mails(IndexHit hit, string storeId, int? hours, out string? error)
    {
        ComMailMarks marks = SameMail.MarksOf(hit);
        return _fixture.Session.FindMails(
            hit.StoreDisplayName!, storeId, hit.FolderSegments,
            new ComMailMarks(marks.Subject, hours == null ? null : marks.TimeUtc!.Value.AddHours(hours.Value), marks.SizeBytes, marks.SenderNames, marks.SenderAddresses), out error);
    }
}
