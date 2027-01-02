// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // Mailboxes of which mail can be on the server alone, and that are searched by what is on this PC (MailboxReadiness.IsGap).
    //
    // Such a search is held back once, and the same one is answered when it brings the code of that refusal (HeldBackOnce). However many
    // mailboxes have a gap, it is one call with one code. Each search has its own, since an AI app often sends several at once. An answer ends it, and the same
    // search later is held back again, but not one that goes on where the answer ended, with a larger top or an earlier before.
    public sealed partial class MailService
    {
        /// <summary>By gap, mailbox and search: how far the last answer went that said it.</summary>
        private readonly ConcurrentDictionary<string, (int Top, DateTime Before)> _answered = new ConcurrentDictionary<string, (int Top, DateTime Before)>();

        /// <summary>What stands against a mailbox. What a search says and answers all the same goes to <see cref="MailboxToJudge.Gaps"/>.</summary>
        private IReadOnlyList<MailboxObstacle> ObstaclesOf(MailboxToJudge mailbox, MailboxFacts facts)
        {
            IReadOnlyList<MailboxObstacle> found = MailboxReadiness.ObstaclesOf(facts);
            mailbox.Gaps = found.Where(MailboxReadiness.IsGap).ToList();
            if (MailboxReadiness.IsConnected(facts.ConnectionMode))
            {
                Close(mailbox, MailboxObstacle.NotConnected);
            }

            if (facts.OnServerOnly == 0)
            {
                Close(mailbox, MailboxObstacle.NotAllHereYet);
            }

            return found.Except(mailbox.Gaps).ToList();
        }

        /// <summary>That gap is closed, and the next one is another.</summary>
        private void Close(MailboxToJudge mailbox, MailboxObstacle gap)
        {
            bool IsClosed(string told) => told.StartsWith(GapOf(mailbox, gap), StringComparison.Ordinal);
            _heldBack.Forget(IsClosed);
            foreach (string answered in _answered.Keys.Where(IsClosed))
            {
                _answered.TryRemove(answered, out _);
            }
        }

        private static string GapOf(MailboxToJudge mailbox, MailboxObstacle gap) => gap + " " + mailbox.StoreEntryId + " ";

        private static IEnumerable<string> GapsOf(IEnumerable<MailboxToJudge> withGaps) => withGaps.SelectMany(m => m.Gaps.Select(g => GapOf(m, g)));

        /// <summary>
        /// What <see cref="HeldBackOnce"/> knows this call by. Where it begins is part of it, unlike in <see cref="_answered"/>: of several that go further back,
        /// sent at once, each is held back.
        /// </summary>
        private static string HeldBackAs(SearchRequest request) => request.HeldBackAs + " " + Before(request).Ticks.ToString(CultureInfo.InvariantCulture);

        private static DateTime Before(SearchRequest request) => request.BeforeUtc ?? DateTime.MaxValue;

        /// <summary>
        /// What makes a call the same search as one before it: all that says what is looked for. Not <c>top</c> and <c>before</c>, which say how
        /// far an answer goes and by which a caller asks for more, and not the length of a snippet. Each value goes with its length, so
        /// that no two searches run into one.
        /// </summary>
        internal static string SameSearch(SearchRequest request)
        {
            return Key(
                "search", request.Query, request.SearchIn, request.From, request.To, request.StoreId, request.FolderId, request.IncludeSubfolders,
                request.AfterUtc?.Ticks, request.UnreadOnly, request.HasAttachments, request.IncludeAttachmentHits, request.IndexOnly,
                request.OrderBySizeDescending);
        }

        /// <summary>The same for a conversation. A mail goes by its entry id, whichever way it was named.</summary>
        private static string SameThread(string? conversationId, string? mail, string? storeId)
        {
            return Key("thread", conversationId, mail?.ToUpperInvariant(), storeId);
        }

        private static string Key(params object?[] values)
        {
            return string.Concat(values
                .Select(v => Convert.ToString(v, CultureInfo.InvariantCulture)!.Trim())
                .Select(v => v.Length.ToString(CultureInfo.InvariantCulture) + ":" + v));
        }

        /// <summary>
        /// Holds a search over mailboxes with a gap back, unless it brought the code of the refusal that told of each of them. It stands before whatever makes
        /// the caller wait, and else right before the answer, so that every other refusal comes first. <paramref name="notOnThisPc"/> is what
        /// the answer says first.
        /// </summary>
        private void HoldBackOnce(SearchRequest request, IReadOnlyList<MailboxToJudge> withGaps, Func<string?> notOnThisPc)
        {
            bool GoesOn(string gap) => _answered.TryGetValue(gap + request.HeldBackAs, out (int Top, DateTime Before) last)
                && (request.Top > last.Top || Before(request) < last.Before);

            string[] toTell = GapsOf(withGaps).Where(gap => !GoesOn(gap)).ToArray();
            if (toTell.Length > 0 && request.Attempt.HoldBack(HeldBackAs(request), toTell) is string code)
            {
                throw SearchRefusalTexts.HeldBack(withGaps, notOnThisPc()!, code);
            }
        }

        /// <summary>
        /// The last step before an answer, and the last thing that can stop one (<see cref="HoldBackOnce"/>). Gives what the answer says first
        /// of the mailboxes with a gap; null when there are none.
        /// </summary>
        private string? GoThrough(SearchRequest request, ProvenSearch proven)
        {
            HoldBackOnce(request, proven.WithGaps, () => proven.NotOnThisPc);

            // An answer that nobody waits for any more is none: the same call sent again still has its code.
            RequestToken().ThrowIfCancellationRequested();
            request.Attempt.WentThrough(HeldBackAs(request));
            foreach (string gap in GapsOf(proven.WithGaps))
            {
                _answered[gap + request.HeldBackAs] = (request.Top, Before(request));
            }

            // Of several servers that find a mailbox searchable at the same moment, the one that takes the mark away says so.
            proven.CameBack.AddRange(
                proven.ComingBack.Where(m => LeftOut.TakeBack(m.StoreEntryId)).Select(m => m.Name).Distinct(StringComparer.OrdinalIgnoreCase));
            return proven.NotOnThisPc;
        }

        /// <summary>What an answer says first: of which mailboxes it was <paramref name="asked"/> of mail can be on the server alone. Null when there are none.</summary>
        private string? NotOnThisPc(SearchStanding asked, NewMailCheck? newMail)
        {
            return SearchRefusalTexts.NotOnThisPc(
                asked.Mailboxes.Select(m => m.Compared.Mailbox), "searched",
                mailbox => NewestSearched(asked.Mailboxes.First(m => m.Compared.Mailbox == mailbox), asked.Judgement, newMail));
        }

        /// <summary>
        /// When the newest mail came in that this search covers in a mailbox, by what the check of new mail read and by the index. Outlook
        /// does not say since when it is not connected, but what came in after that mail is not here. One with a date to come says
        /// nothing about that.
        /// </summary>
        private DateTime? NewestSearched(MailboxStanding standing, SearchJudgement judged, NewMailCheck? newMail)
        {
            MailboxToJudge mailbox = standing.Compared.Mailbox;
            DateTime now = DateTime.UtcNow;
            DateTime? inTheIndex = null;
            if (mailbox.IndexStore != null && mailbox.Folders.Count > 0)
            {
                SearchStanding alone = new SearchStanding(judged, new[] { standing });
                IndexQuery newest = new IndexQuery
                {
                    Scope = mailbox.IndexStore.StorePrefix,
                    FolderPathsAnyOf = FoldersCompared(alone),
                    Admits = SearchedPlaces.Of(alone, everywhere: true).Admits,
                    Kinds = KindFilter.MailKindOnly,
                    ReceivedBeforeUtc = now,
                    Top = 1,
                };
                _index.MakeItFit(newest);
                inTheIndex = OrRefuse("the index's newest mail", () => _index.Search(newest, SearchIndexTimeoutSeconds)).Hits.FirstOrDefault()?.DateReceivedUtc;
            }

            return (newMail?.Seen ?? new List<ComMailBrief>())
                .Where(m => !OutlookComSession.IsReadWhole(m.FolderKind) && string.Equals(m.StoreId, mailbox.StoreEntryId, StringComparison.OrdinalIgnoreCase))
                .Select(m => m.ReceivedTime)
                .Where(received => received < now)
                .Append(inTheIndex)
                .Max();
        }
    }
}
