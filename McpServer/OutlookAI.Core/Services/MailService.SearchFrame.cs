using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // A search answers or refuses (question 260). In this order: the mail Outlook has and the index may not have yet; the
    // index's number of mails per folder; Outlook's own, compared with it; the search; and the index's numbers once more. It
    // answers when the numbers of every folder searched come out, and are the same after the search as before it.
    public sealed partial class MailService
    {
        /// <summary>How often a search asks the index before it says that it keeps changing. It never waits in between.</summary>
        private const int MostSearchRounds = 3;

        /// <summary>
        /// In up to so many folders Outlook is asked again, for a mail that came in while the search was looking. More of them
        /// is an index that is being built.
        /// </summary>
        private const int MostFoldersAskedAgain = 20;

        /// <summary>What the check of new mail read from Outlook for one search.</summary>
        private sealed class NewMailCheck
        {
            internal NewMailCheck(SweepInfo info)
            {
                Info = info;
            }

            internal SweepInfo Info { get; }

            /// <summary>What it read per folder, for the comparison; null when it read nothing.</summary>
            internal NewMailRead? Read { get; set; }

            /// <summary>Every mail it read in the search's scope.</summary>
            internal List<ComMailBrief> Seen { get; } = new List<ComMailBrief>();

            /// <summary>Those the search is after.</summary>
            internal List<ComMailBrief> Matching { get; } = new List<ComMailBrief>();

            /// <summary>
            /// Those of which that cannot be said, because the part that was read does not match and was not all of it. They are
            /// the index's to find, and the search refuses where the index does not hold them yet.
            /// </summary>
            internal List<ComMailBrief> Doubtful { get; } = new List<ComMailBrief>();
        }

        /// <summary>What Outlook itself gave of one mailbox, which the index then need not hold: a mail's own conversation, for thread.</summary>
        private sealed class GivenByOutlook
        {
            internal GivenByOutlook(string? storeEntryId, Func<MailboxStanding, NewMailCheck?, IReadOnlyList<MailboxStanding>> whatIsLeft)
            {
                StoreEntryId = storeEntryId;
                WhatIsLeft = whatIsLeft;
            }

            internal string? StoreEntryId { get; }

            /// <summary>
            /// What stays the index's to answer of that mailbox when it cannot answer for all of it: the folders Outlook did not
            /// give, or the mailbox as it was.
            /// </summary>
            internal Func<MailboxStanding, NewMailCheck?, IReadOnlyList<MailboxStanding>> WhatIsLeft { get; }
        }

        /// <summary>What a search found that may answer.</summary>
        private sealed class ProvenSearch
        {
            internal IndexSearchResult Index { get; set; } = IndexSearchResult.NotQueried();

            internal SweepInfo? Sweep { get; set; }

            /// <summary>The folders, by Outlook's id, of which the index holds every mail by itself.</summary>
            internal IReadOnlyCollection<string> HeldWhole { get; set; } = Array.Empty<string>();

            /// <summary>The hits among the mail read from Outlook.</summary>
            internal List<ComMailBrief> NewMail { get; set; } = new List<ComMailBrief>();

            /// <summary>How many mails with attachments were read from Outlook alone, which reads no attachment's text.</summary>
            internal int NewMailWithAttachments { get; set; }

            /// <summary>A sentence for each mailbox with mails in <see cref="NotSearchableFolder"/>.</summary>
            internal List<string> StandingApart { get; set; } = new List<string>();

            internal IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

            /// <summary>The mailboxes that were left out and take part again from this search on.</summary>
            internal List<string> CameBack { get; } = new List<string>();
        }

        /// <summary>
        /// Runs <paramref name="query"/> where every mail is accounted for, and refuses otherwise. A null query is a mailbox the
        /// index has no place for: that answers only when no mail is there. <paramref name="checkNewMail"/> is told whether it
        /// has to look anew, and <paramref name="given"/> is what Outlook already gave of one mailbox.
        /// </summary>
        private ProvenSearch Prove(
            SearchRequest request, IndexQuery? query, FolderScopeResolution? folderScope, Func<bool, NewMailCheck> checkNewMail, GivenByOutlook? given = null)
        {
            SearchCheckScope scope = new SearchCheckScope
            {
                StoreEntryId = request.ScopeStoreEntryId,
                FolderEntryId = request.ScopeFolderEntryId,
                IncludeSubfolders = request.IncludeSubfolders,
            };
            LeftOutHere leftOut = LookAtLeftOut(scope);
            scope.LeavingOut = leftOut.Out.Select(m => m.StoreEntryId).ToList();
            bool NothingToAnswerFrom() => leftOut.Out.Count > 0 && !leftOut.IsOut(given?.StoreEntryId);
            if (scope.StoreEntryId != null && NothingToAnswerFrom())
            {
                throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]));
            }

            // An attachment is matched by the index alone, and so is everything when the caller wants the index alone.
            bool readsNewMail = !request.IndexOnly && !request.AttachmentHitsOnly;
            NewMailCheck? newMail = request.IndexOnly ? null : checkNewMail(false);
            bool askedAgain = !readsNewMail;
            IndexFolderCounts? counts = null;
            OutlookSide? outlook = null;
            for (int round = 1; ; round++)
            {
                scope.NewMail = newMail?.Read;
                SearchStanding standing = Settle(JudgeSearch(scope, SearchIndexTimeoutSeconds, null, null, counts, ref outlook), scope.NewMail);
                counts = null;
                if (standing.Judgement.Failure == null && standing.Mailboxes.Count == 0 && leftOut.Out.Count > 0)
                {
                    return NothingToAnswerFrom()
                        ? throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]))
                        : Answer(request, IndexSearchResult.NotQueried(), newMail, standing, new HashSet<string>(), leftOut);
                }

                bool noMailbox = standing.Mailboxes.Count == 0;
                standing = WithoutTheGiven(standing, given, newMail, leftOut);
                List<MailboxStanding> cannot = standing.Mailboxes.Where(m => !m.CanAnswer).ToList();
                if (standing.Judgement.Failure != null || noMailbox || cannot.Count > 0)
                {
                    if (cannot.Count > 0 && cannot.All(m => leftOut.IsComingBack(m.Compared.Mailbox.StoreEntryId)))
                    {
                        // It was complete a moment ago and is not now: it stays left out for this search.
                        leftOut.KeepOut(cannot.Select(m => m.Compared.Mailbox.StoreEntryId));
                        scope.LeavingOut = leftOut.Out.Select(m => m.StoreEntryId).ToList();
                        outlook!.Mailboxes.RemoveAll(m => leftOut.IsOut(m.StoreEntryId));
                        counts = standing.Judgement.Counts;
                        continue;
                    }

                    List<string> notComplete = cannot.SelectMany(m => m.FoldersNotComplete).ToList();
                    if (askedAgain || outlook == null || notComplete.Count == 0 || notComplete.Count > MostFoldersAskedAgain
                        || cannot.Any(m => m.Compared.Mailbox.Obstacles.Count > 0 || m.MailsMissing > SweepPerFolderCap))
                    {
                        throw SearchRefusalTexts.Of(standing);
                    }

                    // A mail that came in since Outlook was asked shows as missing: these few folders are read once more.
                    askedAgain = true;
                    newMail = checkNewMail(true);
                    OutlookSide side = outlook;
                    OrRefuse("Outlook's count per folder", () =>
                    {
                        CountAgain(side, new HashSet<string>(notComplete, StringComparer.OrdinalIgnoreCase));
                        return true;
                    });
                    continue;
                }

                var heldWhole = new HashSet<string>(standing.Mailboxes.SelectMany(m => m.HeldWhole), StringComparer.OrdinalIgnoreCase);
                RefuseWhatIsInDoubt(newMail, heldWhole, leftOut);
                if (query == null)
                {
                    MailboxVerdict? held = standing.Mailboxes.Select(m => m.Compared).FirstOrDefault(m => m.Folders.Any(f => f.Held > 0 && f.InOutlook != 0));
                    if (held != null)
                    {
                        throw SearchRefusalTexts.CopiesNotToldApart(held.Mailbox.Name, held.Mailbox.StoreId);
                    }

                    return Answer(request, IndexSearchResult.NotQueried(), newMail, standing, heldWhole, leftOut);
                }

                RefuseAnotherCopy(standing, folderScope);
                query.Admits = SearchedPlaces.Of(standing, everywhere: folderScope == null).Admits;
                if (query.FolderPathsAnyOf != null)
                {
                    query.FolderPathsAnyOf = FoldersCompared(standing);
                }

                IndexSearchResult found = OrRefuse("the index's answer to the search", () => _index.Value.Search(query, SearchIndexTimeoutSeconds));
                IReadOnlyList<StoreScopeInfo> indexStores = outlook!.IndexStores;
                counts = OrRefuse("the index's count per folder", () => CountIndex(indexStores, SearchIndexTimeoutSeconds));
                bool tooMany = found.CandidatesExhausted && found.RowsScanned >= WsSqlBuilder.MaxTop;
                bool stoodStill = SameNumbers(standing, counts);
                if (stoodStill && !found.CandidatesExhausted)
                {
                    return Answer(request, found, newMail, standing, heldWhole, leftOut);
                }

                if (tooMany || round >= MostSearchRounds)
                {
                    throw stoodStill ? SearchRefusalTexts.NotAllSifted(tooMany) : SearchRefusalTexts.IndexChanging();
                }
            }
        }

        /// <summary>The standing with <see cref="GivenByOutlook.WhatIsLeft"/> in the place of the mailbox Outlook read, where that cannot answer.</summary>
        private static SearchStanding WithoutTheGiven(SearchStanding standing, GivenByOutlook? given, NewMailCheck? newMail, LeftOutHere leftOut)
        {
            // A mailbox that may take part again has to be complete by itself, or it stays left out.
            bool IsGiven(MailboxStanding m) => !m.CanAnswer && !leftOut.IsComingBack(m.Compared.Mailbox.StoreEntryId)
                && string.Equals(m.Compared.Mailbox.StoreEntryId, given!.StoreEntryId, StringComparison.OrdinalIgnoreCase);
            return given == null
                ? standing
                : new SearchStanding(
                    standing.Judgement, standing.Mailboxes.SelectMany(m => IsGiven(m) ? given.WhatIsLeft(m, newMail) : new[] { m }).ToList());
        }

        private ProvenSearch Answer(
            SearchRequest request, IndexSearchResult found, NewMailCheck? newMail, SearchStanding standing, HashSet<string> heldWhole, LeftOutHere leftOut)
        {
            // Where the index holds the Outbox whole it is the better of the two: it has the whole text.
            bool FromOutlook(ComMailBrief mail) => !leftOut.IsOut(mail.StoreId)
                && !(mail.FolderKind == OutlookComSession.WholeSweptFolderKind && mail.FolderEntryId != null && heldWhole.Contains(mail.FolderEntryId));
            ProvenSearch answer = new ProvenSearch
            {
                Index = found,
                Sweep = newMail?.Info,
                HeldWhole = heldWhole,
                NewMail = newMail?.Matching.Where(FromOutlook).ToList() ?? new List<ComMailBrief>(),
                NewMailWithAttachments = newMail?.Seen.Count(m => m.HasAttachments != false && FromOutlook(m)
                    && (m.FolderEntryId == null || !heldWhole.Contains(m.FolderEntryId))) ?? 0,
                StandingApart = standing.Mailboxes
                    .Select(m => m.Compared.Mailbox)
                    .Where(m => m.NotSearchableMails > 0)
                    .Select(m => SearchRefusalTexts.StandingApart(m.Name, m.NotSearchableMails))
                    .ToList(),
                NotSearched = leftOut.Out.Count == 0
                    ? null
                    : leftOut.Out
                        .Select(m => new NotSearchedMailbox { Store = m.Name, StoreId = leftOut.StoreIdOf(m), Reason = m.Reason, Since = m.SinceUtc })
                        .ToList(),
            };

            // Of several servers that find it searchable at the same moment, the one that takes the mark away says so.
            answer.CameBack.AddRange(leftOut.Back.Where(m => LeftOut.TakeBack(m.StoreEntryId)).Select(m => m.Name));
            return answer;
        }

        /// <summary>
        /// Refuses for new mail that was not read whole and does not match as far as it was read, unless the index holds every
        /// mail of its folder: then the index has searched it.
        /// </summary>
        private static void RefuseWhatIsInDoubt(NewMailCheck? newMail, HashSet<string> heldWhole, LeftOutHere leftOut)
        {
            IGrouping<string, ComMailBrief>? folder = newMail?.Doubtful
                .Where(m => !leftOut.IsOut(m.StoreId) && (m.FolderEntryId == null || !heldWhole.Contains(m.FolderEntryId)))
                .GroupBy(m => m.FolderEntryId ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();
            if (folder != null)
            {
                ComMailBrief first = folder.First();
                throw SearchRefusalTexts.NewMailNotRead(
                    first.StoreDisplayName, null, first.FolderPath ?? first.FolderName, OutlookIds.FolderIdFromEntryId(first.FolderEntryId), folder.Count());
            }
        }

        /// <summary>The copy of a mailbox that was counted has to be the copy that is searched.</summary>
        private static void RefuseAnotherCopy(SearchStanding standing, FolderScopeResolution? folderScope)
        {
            if (folderScope?.Scope == null)
            {
                return;
            }

            MailboxToJudge? another = standing.Mailboxes
                .Select(m => m.Compared.Mailbox)
                .FirstOrDefault(m => m.IndexStore != null && !folderScope.Scope.StartsWith(m.IndexStore.StorePrefix, StringComparison.OrdinalIgnoreCase));
            if (another != null)
            {
                throw SearchRefusalTexts.CopiesNotToldApart(another.Name, another.StoreId);
            }
        }

        /// <summary>
        /// The very folders that were compared, as the index writes them: the list a shared mailbox's folder was looked up in is
        /// remembered for some minutes, and a folder made since would be left out. Null, the whole mailbox, when one statement
        /// cannot name them all; what stands elsewhere is no hit then either.
        /// </summary>
        private static IReadOnlyList<string>? FoldersCompared(SearchStanding standing)
        {
            List<string> paths = standing.Mailboxes
                .Select(m => m.Compared.Mailbox)
                .Where(m => m.IndexStore != null)
                .SelectMany(m => m.Folders.Select(f => FolderPathInIndex(m.IndexStore!, m.IndexPathOf(f))))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            return paths.Count > FolderScopeResolver.DelegateFolderOrSetCap ? null : paths;
        }

        /// <summary>Whether the index holds as many mails of every folder searched as it did when it was compared.</summary>
        private static bool SameNumbers(SearchStanding standing, IndexFolderCounts now)
        {
            return !now.Cut && standing.Mailboxes
                .Select(m => m.Compared)
                .Where(m => m.Mailbox.IndexStore != null)
                .All(m => m.Folders.All(f => now.CountOf(m.Mailbox.IndexStore!, f.IndexPath) == f.Held));
        }

        /// <summary>Turns a step that fails into the refusal that names it. What is wrong with the request itself stays its own error.</summary>
        private T OrRefuse<T>(string step, Func<T> ask)
        {
            try
            {
                return ask();
            }
            catch (Exception ex) when (ex is not OutOfMemoryException && ex is not SearchRefusedException && ex is not ArgumentException)
            {
                throw SearchRefusalTexts.Of(new SearchStanding(NotJudged(step, ex, 0), Array.Empty<MailboxStanding>()));
            }
        }

        // ------------------------------------------------------------------ mailboxes left out (question 270)

        /// <summary>The mailboxes left out that this search would cover.</summary>
        private sealed class LeftOutHere
        {
            private readonly Dictionary<string, string?> _storeIds = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);

            /// <summary>Those that stay out, by their name now.</summary>
            internal List<LeftOutMailbox> Out { get; } = new List<LeftOutMailbox>();

            /// <summary>Those that can be searched again.</summary>
            internal List<LeftOutMailbox> Back { get; } = new List<LeftOutMailbox>();

            internal void Add(LeftOutMailbox mark, ComStoreDetail store, bool complete)
            {
                _storeIds[mark.StoreEntryId] = MailService.StoreIdOf(store);
                (complete ? Back : Out).Add(new LeftOutMailbox
                {
                    StoreEntryId = mark.StoreEntryId, Name = store.DisplayName, Reason = mark.Reason, SinceUtc = mark.SinceUtc, UserDirection = mark.UserDirection,
                });
            }

            internal string? StoreIdOf(LeftOutMailbox mark) => _storeIds.TryGetValue(mark.StoreEntryId, out string? id) ? id : null;

            internal bool IsOut(string? storeEntryId) => Holds(Out, storeEntryId);

            internal bool IsComingBack(string? storeEntryId) => Holds(Back, storeEntryId);

            internal void KeepOut(IEnumerable<string?> storeEntryIds)
            {
                List<LeftOutMailbox> stay = Back.Where(m => storeEntryIds.Contains(m.StoreEntryId, StringComparer.OrdinalIgnoreCase)).ToList();
                Out.AddRange(stay);
                Back.RemoveAll(stay.Contains);
            }

            private static bool Holds(List<LeftOutMailbox> mailboxes, string? storeEntryId)
            {
                return mailboxes.Any(m => string.Equals(m.StoreEntryId, storeEntryId, StringComparison.OrdinalIgnoreCase));
            }
        }

        /// <summary>
        /// The mailboxes left out that this search would cover, and which of them can be searched again: the cheap look first,
        /// whether anything is known to stand against it, and the comparison of its folders only when nothing is. It names the
        /// mailbox of <paramref name="scope"/> where only its folder is known.
        /// </summary>
        private LeftOutHere LookAtLeftOut(SearchCheckScope scope)
        {
            LeftOutHere here = new LeftOutHere();
            IReadOnlyList<LeftOutMailbox> marks = LeftOut.Read();
            if (marks.Count == 0)
            {
                return here;
            }

            IReadOnlyList<ComStoreDetail> open = OrRefuse("Outlook's list of mailboxes", () => AskOutlook(GetStoreListing, null));
            if (scope.StoreEntryId == null && scope.FolderEntryId != null)
            {
                scope.StoreEntryId = OrRefuse("Outlook's mailbox of the folder", () => StoreEntryIdOfFolder(scope.FolderEntryId, null, open));
            }

            var covered = marks
                .Select(mark => (Mark: mark, Store: StoreWithEntryId(open, mark.StoreEntryId)))
                .Where(m => m.Store != null && (scope.StoreEntryId == null || string.Equals(m.Mark.StoreEntryId, scope.StoreEntryId, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            if (covered.Count == 0)
            {
                return here;
            }

            SearchCheckScope theirs = new SearchCheckScope { Only = covered.Select(m => m.Mark.StoreEntryId).ToList(), ObstaclesFirst = true };
            SearchStanding standing = Settle(JudgeSearch(theirs, SearchIndexTimeoutSeconds, null, null), null);
            foreach ((LeftOutMailbox mark, ComStoreDetail? store) in covered)
            {
                here.Add(mark, store!, standing.Mailboxes.Any(m =>
                    m.CanAnswer && string.Equals(m.Compared.Mailbox.StoreEntryId, mark.StoreEntryId, StringComparison.OrdinalIgnoreCase)));
            }

            return here;
        }
    }
}
