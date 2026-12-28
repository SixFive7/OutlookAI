using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.ExceptionServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // thread: a whole conversation, or a refusal (question 260). Members come from two places: the index, over every mailbox,
    // and Outlook's own conversation of the mail passed as id, which reaches the mailbox that mail stands in. A mailbox
    // answers when the index holds all of its mail, or when Outlook gave its part of the conversation; for any other the
    // call is refused.
    public sealed partial class MailService
    {
        /// <summary>
        /// Time budget for Outlook's own conversation: the new-mail check's, because it is the same kind of work, and so
        /// the same class of operation (<c>ComOperationClasses</c>), against which a budget is judged. It carries the
        /// connect floor too: this may be the call that starts Outlook.
        /// </summary>
        public const int ThreadWalkBudgetMs = SweepBudgetMs;

        /// <summary>
        /// How often the index is held against Outlook for one call while it gives another list of members before that look
        /// than after it. Once is the rule; a mail that comes in meanwhile takes a second look, and an index that changes
        /// under three of them is being worked on.
        /// </summary>
        internal const int ThreadLooksAtMost = 3;

        /// <summary>The reason word when all that was asked for is left out of searches.</summary>
        internal const string ThreadLeftOutReason = "leftOut";

        private const string NoThreadAnswer = "No answer: a mail of this conversation could be missing. ";

        /// <summary>
        /// Resolves a conversation by its id, by one of its mails, or both. <paramref name="storeId"/> has the index asked
        /// about that mailbox alone; one that cannot be looked up has it asked about all of them.
        /// </summary>
        /// <exception cref="SearchRefusedException">A member could be missing: the index is not complete for a mailbox, and Outlook did not make up for it.</exception>
        public ThreadOutcome Thread(string? conversationId, string? id, string? storeId, int top = ThreadTopDefault)
        {
            top = Clamp(top, 1, ThreadTopCap);
            if (conversationId == null && id == null)
            {
                throw new ArgumentException("Provide conversation_id (from a hit) or id (a hit id / EntryID).");
            }

            Stopwatch stopwatch = Stopwatch.StartNew();
            (ComStoreDetail? only, string? indexScope, bool widened) = ResolveThreadScope(storeId);
            if (conversationId == null && _hits.TryGetValue(id!, out CachedHit? referenced))
            {
                conversationId = referenced.IndexHit?.ConversationId;
            }

            // Outlook first: what comes in after it is in the index's answer, which is asked for later.
            ThreadLiveInfo live = new ThreadLiveInfo { Error = "NoAnchorItem" };
            ComConversation? walk = null;
            Exception? walkFailure = null;
            if (id != null)
            {
                try
                {
                    walk = ReadConversationInOutlook(id, top, live);
                }
                catch (Exception ex) when (conversationId != null && ex is not OutOfMemoryException)
                {
                    walkFailure = ex;
                    live.Error = DescribeWalkFailure(ex);
                }
            }

            conversationId ??= walk?.ConversationId;
            List<NotSearchedMailbox> notSearched = new List<NotSearchedMailbox>();
            IReadOnlyList<IndexHit> indexed = conversationId == null
                ? Array.Empty<IndexHit>()
                : ReadIndexedMembers(conversationId, only, indexScope, walk, walkFailure, notSearched);

            IReadOnlyList<ComMailBrief> added = walk == null
                ? Array.Empty<ComMailBrief>()
                : FreshMerge.SelectFreshOnly(walk.Members, indexed, DedupeToleranceSeconds, out _);
            live.MembersAdded = added.Count;

            // The newest survive the cap, and the answer reads oldest first.
            List<HitSummary> hits = indexed
                .Select(hit => (Received: hit.DateReceivedUtc, Register: (Func<HitSummary>)(() => RegisterIndexHit(hit, SnippetCharsDefault))))
                .Concat(added.Select(item => (Received: ToUtc(item.ReceivedTime), Register: (Func<HitSummary>)(() => RegisterLiveHit(item, snippetChars: 0, source: "com")))))
                .OrderByDescending(member => member.Received ?? DateTime.MinValue)
                .Take(top)
                .Reverse()
                .Select(member => member.Register())
                .ToList();

            stopwatch.Stop();
            return new ThreadOutcome
            {
                ConversationId = conversationId,
                Source = indexed.Count > 0 || walk == null ? "index" : "com",
                Hits = hits,
                Truncated = indexed.Count + added.Count > top || walk?.More == true || indexed.Count >= WsSqlBuilder.MaxTop,
                ScopeWidened = widened ? true : (bool?)null,
                ScopeStore = only?.DisplayName,
                NotSearched = notSearched.Count == 0 ? null : notSearched,
                Live = live,
                Advice = DescribeThreadScope(conversationId == null, widened, only?.DisplayName, walk?.StoreDisplayName),
                ElapsedMs = stopwatch.ElapsedMilliseconds,
            };
        }

        /// <summary>
        /// The mailbox a <c>store_id</c> names and its place in the index. Widened, with neither, when that mailbox cannot be
        /// looked up: the conversation is pinned by its id, so asking everywhere returns no other mail. A value that is no
        /// store ID at all is refused: a mistyped one must not pass for a mailbox.
        /// </summary>
        private (ComStoreDetail? Store, string? IndexScope, bool Widened) ResolveThreadScope(string? storeId)
        {
            if (storeId == null)
            {
                return (null, null, false);
            }

            if (!OutlookIds.TryDecodeStoreId(storeId, "store_id", out _, out string? problem))
            {
                throw new ArgumentException(problem, "store_id");
            }

            try
            {
                ComStoreDetail store = ResolveStoreId(storeId, "store_id");
                string? scope = ResolveFolderScope(store, store.DisplayName, null, includeSubfolders: true).Scope;
                return scope == null ? (null, null, true) : (store, scope, false);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // Outlook or the index that does not answer here does not answer the look below either, which says so.
                return (null, null, true);
            }
        }

        /// <summary>Outlook's own conversation of the mail <paramref name="id"/> names, and what of it goes into the answer's own account.</summary>
        private ComConversation ReadConversationInOutlook(string id, int top, ThreadLiveInfo live)
        {
            Stopwatch clock = Stopwatch.StartNew();
            try
            {
                (string entryId, string? storeId, _, _, _) = ResolveToEntryId(id);
                ComConversation walk = _gateway.Run(
                    s => s.TryGetConversationItems(entryId, storeId, top, out string? error)
                        ?? throw new InvalidOperationException("Conversation walk failed (" + (error ?? "unknown") + ")."),
                    ThreadWalkBudgetMs,
                    allowConnectFloor: true);
                live.Performed = true;
                live.Error = walk.NotWhole;
                live.AnchorStore = string.IsNullOrEmpty(walk.StoreDisplayName) ? null : walk.StoreDisplayName;
                live.MembersWalked = walk.Members.Count;
                return walk;
            }
            finally
            {
                live.ElapsedMs = clock.ElapsedMilliseconds;
            }
        }

        /// <summary>
        /// The members the index holds, once it is shown that no mailbox can hold another. The index is asked before and
        /// after it is held against Outlook, and both answers have to be the same: a mail it takes in between is then in the
        /// answer, and a moment in which it holds nothing (measured 2026-12-28) is not taken for an empty conversation.
        /// </summary>
        private IReadOnlyList<IndexHit> ReadIndexedMembers(
            string conversationId, ComStoreDetail? only, string? indexScope, ComConversation? walk, Exception? walkFailure, List<NotSearchedMailbox> notSearched)
        {
            IReadOnlyList<IndexHit>? rows = TryAskForConversation(conversationId, indexScope, out Exception? failure);
            if (walkFailure != null && rows?.Count == 0)
            {
                // The index knows nothing of this conversation: why the mail that was named does not open says more.
                ExceptionDispatchInfo.Capture(walkFailure).Throw();
            }

            for (int look = 1; ; look++)
            {
                SearchStanding standing = LookAt(new SearchCheckScope { StoreEntryId = only?.StoreId });
                IReadOnlyList<IndexHit> members = JudgeMembers(standing, rows ?? Array.Empty<IndexHit>(), walk, notSearched);
                IReadOnlyList<IndexHit>? again = TryAskForConversation(conversationId, indexScope, out failure);
                if (rows != null && again != null && new HashSet<string>(rows.Select(r => r.ItemUrl)).SetEquals(again.Select(r => r.ItemUrl)))
                {
                    return RefuseWrongConversation(conversationId, rows, walk, standing) is SearchRefusedException wrong ? throw wrong : members;
                }

                if (look == ThreadLooksAtMost || (rows == null && again == null))
                {
                    throw new SearchRefusedException(
                        new SearchRefusal { Reason = failure == null ? "behind" : "notChecked", AskAgainInSeconds = (int)DifferenceWatch.AnnouncementTime.TotalSeconds },
                        NoThreadAnswer + (failure == null
                            ? "The index keeps changing while it is read."
                            : "The index did not give the conversation: " + failure.Message));
                }

                rows = again;
            }
        }

        /// <summary>Every row of the conversation, or null when the index did not answer.</summary>
        private IReadOnlyList<IndexHit>? TryAskForConversation(string conversationId, string? indexScope, out Exception? failure)
        {
            failure = null;
            try
            {
                IndexSearchResult result = _index.Value.Search(
                    new IndexQuery
                    {
                        Scope = indexScope,

                        // Message rows of every item class: a meeting request and its acceptances share the mail's
                        // ConversationID and index as 'calendar', and they are members.
                        Kinds = KindFilter.MessagesOnly,
                        ConversationIdEquals = conversationId,

                        // All of them, so that no row that is dropped takes the place of one that counts.
                        Top = WsSqlBuilder.MaxTop,
                    },
                    SearchIndexTimeoutSeconds);
                UseOutlookStoreNames(result.Hits);
                return result.Hits;
            }
            catch (Exception ex) when (ex is not ArgumentException && ex is not OutOfMemoryException)
            {
                failure = ex;
                return null;
            }
        }

        /// <summary>
        /// The rows that are members, when <paramref name="standing"/> shows that there can be no others; a refusal when not.
        /// Only the index store a mailbox was held against counts for it: a copy of it, the place where a data file stood
        /// before, and a mailbox that is left out give no members.
        /// </summary>
        private IReadOnlyList<IndexHit> JudgeMembers(
            SearchStanding standing, IReadOnlyList<IndexHit> rows, ComConversation? walk, List<NotSearchedMailbox> notSearched)
        {
            if (standing.Judgement.Failure != null || standing.Mailboxes.Count == 0)
            {
                throw RefuseUnchecked(standing.Judgement);
            }

            Dictionary<string, LeftOutMailbox> leftOut = LeftOut.Read()
                .Select(m => (Id: StoreIdForEntries(m.StoreEntryId, null), Mailbox: m))
                .Where(m => m.Id != null)
                .GroupBy(m => m.Id!, m => m.Mailbox, StringComparer.Ordinal)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
            bool IsLeftOut(MailboxStanding m) => m.Compared.Mailbox.StoreId != null && leftOut.ContainsKey(m.Compared.Mailbox.StoreId);
            List<MailboxStanding> read = standing.Mailboxes.Where(m => !IsLeftOut(m)).ToList();
            List<MailboxToJudge> skipped = standing.Mailboxes.Where(IsLeftOut).Select(m => m.Compared.Mailbox).ToList();
            notSearched.Clear();
            notSearched.AddRange(skipped.Select(m => new NotSearchedMailbox
            {
                Store = m.Name, StoreId = m.StoreId, Reason = leftOut[m.StoreId!].Reason, Since = leftOut[m.StoreId!].SinceUtc,
            }));
            if (read.Count == 0 && walk == null)
            {
                throw RefuseLeftOut(notSearched[0]);
            }

            string? walkedId = walk == null ? null : StoreIdForEntries(walk.StoreEntryId, null);
            List<MailboxStanding> atFault = new List<MailboxStanding>();
            foreach (MailboxStanding one in read.Where(m => !m.CanAnswer))
            {
                MailboxToJudge mailbox = one.Compared.Mailbox;
                if (walkedId != null && walkedId == mailbox.StoreId && OutlookGaveAllOf(mailbox, rows.Where(r => HoldsRow(mailbox, r)), walk!))
                {
                    atFault.AddRange(FoldersApartAtFault(walk!));
                }
                else
                {
                    atFault.Add(one);
                }
            }

            if (atFault.Count > 0)
            {
                throw RefuseIncomplete(standing.Judgement, atFault);
            }

            return rows
                .Where(r => !skipped.Any(m => HoldsRow(m, r)))
                .Where(r => r.StorePrefix == null || read.Any(m => IsInIndexStoreOf(m.Compared.Mailbox, r)))
                .ToList();
        }

        /// <summary>
        /// A refusal when what the index gave for <paramref name="conversationId"/> is not the conversation Outlook has: then
        /// it says nothing of the other mailboxes. It is another one when none of its mails is one of Outlook's by subject,
        /// though the index holds all mail where Outlook has them, or Outlook itself gives the conversation another ID.
        /// </summary>
        private SearchRefusedException? RefuseWrongConversation(
            string conversationId, IReadOnlyList<IndexHit> rows, ComConversation? walk, SearchStanding standing)
        {
            if (walk == null
                || !walk.Members.Any(m => m.StoreId == walk.StoreEntryId && IsMailTheIndexTakes(m))
                || rows.Any(r => walk.Members.Any(m => string.Equals(m.Subject ?? string.Empty, r.Subject ?? string.Empty, StringComparison.Ordinal))))
            {
                return null;
            }

            string? storeId = StoreIdForEntries(walk.StoreEntryId, null);
            bool sameId = string.Equals(conversationId, walk.ConversationId, StringComparison.OrdinalIgnoreCase);
            if (sameId && !standing.Mailboxes.Any(m => m.CanAnswer && m.Compared.Mailbox.IndexStore != null && m.Compared.Mailbox.StoreId == storeId))
            {
                return null;
            }

            return new SearchRefusedException(
                new SearchRefusal { Reason = "notChecked", Store = walk.StoreDisplayName, StoreId = storeId },
                NoThreadAnswer + (sameId
                    ? "The index holds the mail of '" + walk.StoreDisplayName + "', and none of it under the ID Outlook gives this conversation, so it cannot be asked for the other mails."
                    : "The mails the index has under conversation_id are not those of the mail passed as id. Call thread with id alone."));
        }

        /// <summary>
        /// Whether Outlook's own conversation is all of it in this mailbox, <see cref="ComConversation.FoldersApart"/> aside.
        /// What keeps a mailbox from being whole on this PC, such as a period of mail that is not downloaded, is no matter
        /// here: those folders are judged with the same obstacle and refuse by it.
        /// </summary>
        private static bool OutlookGaveAllOf(MailboxToJudge mailbox, IEnumerable<IndexHit> held, ComConversation walk)
        {
            // Of a shared mailbox the index holds nothing of, Outlook does not say whether it keeps all of it here.
            if (walk.NotWhole != null || mailbox.Obstacles.Contains(MailboxObstacle.SharedNotInTheIndex))
            {
                return false;
            }

            // A member the index holds and Outlook's conversation lacks shows that this conversation is not all there is.
            DateTime? oldest = walk.More ? walk.Members.Min(m => ToUtc(m.ReceivedTime)) : null;
            return held.All(r =>
                r.DateReceivedUtc <= oldest
                || walk.FoldersApart.Any(f => string.Equals(f.Name, r.FolderSegments.ElementAtOrDefault(mailbox.FiledAs == null ? 0 : 1), StringComparison.OrdinalIgnoreCase))
                || walk.Members.Any(m => FreshMerge.IsDuplicate(m, r, DedupeToleranceSeconds)));
        }

        /// <summary>The folders Outlook leaves out of a conversation, each judged by the index: those that cannot answer.</summary>
        private IEnumerable<MailboxStanding> FoldersApartAtFault(ComConversation walk)
        {
            foreach (ComDefaultFolderInfo folder in walk.FoldersApart)
            {
                SearchStanding standing = LookAt(new SearchCheckScope { StoreEntryId = walk.StoreEntryId, FolderEntryId = folder.EntryId });
                if (standing.Judgement.Failure != null)
                {
                    throw RefuseUnchecked(standing.Judgement);
                }

                foreach (MailboxStanding one in standing.Mailboxes.Where(m => !m.CanAnswer))
                {
                    yield return one;
                }
            }
        }

        /// <summary>Whether the index has to hold this member: a contact or an appointment it may leave out, and a mail in "Not searchable" it cannot read.</summary>
        private static bool IsMailTheIndexTakes(ComMailBrief member)
        {
            return OutlookComSession.IsMailItemClass(member.MessageClass) && !NotSearchableFolder.Holds(member.FolderPath);
        }

        private static bool IsInIndexStoreOf(MailboxToJudge mailbox, IndexHit row)
        {
            return mailbox.IndexStore != null && string.Equals(mailbox.IndexStore.StorePrefix, row.StorePrefix, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>Whether a row is this mailbox's: a shared mailbox's rows stand below its name in the index store of the account that opened it.</summary>
        internal static bool HoldsRow(MailboxToJudge mailbox, IndexHit row)
        {
            return IsInIndexStoreOf(mailbox, row)
                && (mailbox.FiledAs == null
                    ? row.StoreType != 1
                    : row.StoreType == 1 && string.Equals(row.FolderSegments.FirstOrDefault(), mailbox.FiledAs, StringComparison.OrdinalIgnoreCase));
        }

        // The refusals' words are SearchRefusalTexts' to say once that is there (stream S4): these three then only choose.

        private static SearchRefusedException RefuseIncomplete(SearchJudgement judged, IReadOnlyList<MailboxStanding> atFault)
        {
            MailboxStanding worst = atFault[0];
            MailboxToJudge mailbox = worst.Compared.Mailbox;
            string? folderEntryId = worst.Folder?.FolderEntryIds.FirstOrDefault();
            List<string> others = atFault.Select(m => m.Compared.Mailbox.Name).Where(name => name != mailbox.Name).Distinct().ToList();
            return new SearchRefusedException(
                new SearchRefusal
                {
                    Reason = worst.Remedy!.Reason,
                    Store = mailbox.Name,
                    StoreId = mailbox.StoreId,
                    Folder = worst.Folder?.Path,
                    FolderId = OutlookIds.FolderIdFromEntryId(folderEntryId),
                    InOutlook = worst.Folder?.InOutlook,
                    InIndex = worst.Folder?.InIndex,
                    AskAgainInSeconds = worst.Verdict == SearchVerdict.Behind
                        ? NextLook(atFault.Select(m => m.Compared).ToList(), judged.Windows)?.Seconds ?? (int)DifferenceWatch.AnnouncementTime.TotalSeconds
                        : (int?)null,
                    AlsoNotComplete = others.Count == 0 ? null : others,
                },
                NoThreadAnswer + (mailbox.Obstacles.Count > 0
                    ? MailboxReadiness.Describe(mailbox.Obstacles[0], mailbox.Name, mailbox.FoldersNotReadBecause)
                    : "The index does not hold every mail of '" + worst.Folder!.Path + "' in '" + mailbox.Name + "'."));
        }

        private static SearchRefusedException RefuseUnchecked(SearchJudgement judged)
        {
            return new SearchRefusedException(
                new SearchRefusal { Reason = "notChecked" },
                NoThreadAnswer + (judged.Failure == null
                    ? "Outlook has no mailbox open."
                    : "Whether the index is complete could not be checked: " + judged.FailedStep + " did not come (" + judged.Failure.Message + ")."));
        }

        private static SearchRefusedException RefuseLeftOut(NotSearchedMailbox mailbox)
        {
            return new SearchRefusedException(
                new SearchRefusal { Reason = ThreadLeftOutReason, Store = mailbox.Store, StoreId = mailbox.StoreId },
                NoThreadAnswer + "'" + mailbox.Store + "' is left out of searches since "
                + mailbox.Since.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                + ". Pass the id of a mail of the conversation: Outlook then reads it itself.");
        }

        /// <summary>
        /// One content-free word for why Outlook gave no conversation (S4: never a subject, never a body). An Outlook that
        /// is not there and a time limit carry sentences this product wrote, so those pass through.
        /// </summary>
        private static string DescribeWalkFailure(Exception ex)
        {
            return ex switch
            {
                ArgumentException => "UnknownAnchorId",
                OutlookUnavailableException => ex.Message,
                TimeoutException => ex.Message,
                System.Runtime.InteropServices.COMException com => ComObjects.DescribeFailure(com),
                InvalidOperationException => "ConversationWalkFailed",
                _ => ex.GetType().Name,
            };
        }

        /// <summary>
        /// Which mailboxes the answer is about, where that is not simply all of them. None of these is a gap: a mailbox the
        /// caller chose is all that was asked for. Pure.
        /// </summary>
        internal static IReadOnlyList<string>? DescribeThreadScope(bool withoutConversationId, bool widened, string? onlyStore, string? walkedStore)
        {
            List<string> advice = new List<string>();
            if (withoutConversationId)
            {
                advice.Add("Outlook gives this mail no conversation ID, so it stands alone here. Whether other mails belong to it cannot be told.");
            }

            if (widened)
            {
                advice.Add("The mailbox of this store_id could not be looked up in the index, so every mailbox was read. list_accounts gives the IDs.");
            }

            if (onlyStore != null)
            {
                advice.Add("Only '" + onlyStore + "' was read"
                    + (string.IsNullOrEmpty(walkedStore) || string.Equals(walkedStore, onlyStore, StringComparison.OrdinalIgnoreCase)
                        ? string.Empty
                        : ", and what Outlook itself has of this conversation in '" + walkedStore + "'")
                    + ". Call thread without store_id for its mails in every mailbox.");
            }

            return advice.Count > 0 ? advice : null;
        }
    }
}
