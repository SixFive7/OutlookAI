// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
    // A search answers or refuses. In this order: the mail Outlook has and the index may not have yet; the index's
    // number of mails per folder; Outlook's own, compared with it; the search; and the index's numbers once more. It
    // answers when the numbers of every folder searched come out, and are the same after the search as before it.
    public sealed partial class MailService
    {
        /// <summary>How often a search asks the index before it says that it is changing, and waits before it looks again.</summary>
        private const int MostSearchRounds = 3;

        /// <summary>
        /// In up to so many folders Outlook is asked again, for a mail that came in while the search was looking. More of them
        /// is an index that is being built.
        /// </summary>
        private const int MostFoldersAskedAgain = 20;

        /// <summary>
        /// The most drafts one search opens, of which neither the beginning of their text nor the index can say whether they are
        /// hits. One to a few people takes some tens of milliseconds, and after two seconds Outlook opens no other
        /// (<see cref="IOutlookSession.ReadDrafts"/>).
        /// </summary>
        internal const int MostDraftsOpened = 25;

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

            /// <summary>Why Outlook gave nothing at all; null when it did, and when it was not asked.</summary>
            internal Exception? Failure { get; set; }

            /// <summary>See <see cref="ComSweepResult.DraftsNotRead"/>.</summary>
            internal HashSet<string> DraftsNotRead { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>Every mail it read in the search's scope.</summary>
            internal List<ComMailBrief> Seen { get; } = new List<ComMailBrief>();

            /// <summary>Those the search is after.</summary>
            internal List<ComMailBrief> Matching { get; } = new List<ComMailBrief>();

            /// <summary>
            /// Those of which that cannot be said, because the part that was read does not match and was not all of it, or because only the
            /// index can say (<see cref="FreshMerge.MatchesWords"/>). They are the index's to find, and the search refuses where the index
            /// does not hold them yet.
            /// </summary>
            internal List<ComMailBrief> Doubtful { get; } = new List<ComMailBrief>();

            /// <summary>
            /// Those with an attachment in which a word that was asked for may stand: of what else was asked for nothing rules them out.
            /// Outlook reads no text of an attachment. Empty for a search that is about no such text.
            /// </summary>
            internal List<ComMailBrief> WithAttachments { get; } = new List<ComMailBrief>();

            /// <summary>How many of those Windows Search passed over and was asked to read again (<see cref="AskForTheirAttachments"/>).</summary>
            internal int AttachmentsPassedOver { get; set; }

            /// <summary>Whether Windows Search takes in what was announced just now, and none of those has waited for longer than that takes.</summary>
            internal bool AttachmentsSoon { get; set; }

            /// <summary>
            /// Drops what it read in "Sync Issues": a check that starts at the top of a mailbox by its folder id reads that too,
            /// and knows a folder by its name only.
            /// </summary>
            internal void LeaveOut(HashSet<string> syncIssues)
            {
                foreach (List<ComMailBrief> mails in new[] { Matching, Doubtful, WithAttachments, Seen })
                {
                    mails.RemoveAll(m => m.FolderEntryId != null && syncIssues.Contains(m.FolderEntryId));
                }
            }

            /// <summary>Looks at mails that were opened as the check looks at those it read; null when it read nothing.</summary>
            internal Func<IReadOnlyList<ComMailBrief>, NewMailCheck>? Sift { get; set; }
        }

        /// <summary>What Outlook itself gave of one mailbox, which the index then need not hold: a mail's own conversation, for thread.</summary>
        private sealed class GivenByOutlook
        {
            internal GivenByOutlook(string? storeEntryId, Func<MailboxStanding, SearchCheckScope, IReadOnlyList<MailboxStanding>> whatIsLeft)
            {
                StoreEntryId = storeEntryId;
                WhatIsLeft = whatIsLeft;
            }

            internal string? StoreEntryId { get; }

            /// <summary>
            /// What stays the index's to answer of that mailbox when it cannot answer for all of it: the folders Outlook did not
            /// give, or the mailbox as it was. It is told the scope the mailbox was judged by, whose numbers it uses again.
            /// </summary>
            internal Func<MailboxStanding, SearchCheckScope, IReadOnlyList<MailboxStanding>> WhatIsLeft { get; }
        }

        /// <summary>
        /// What was settled of Drafts, which the check read whole. The search has Outlook's drafts and nothing of the index's,
        /// whatever the numbers: a draft that was made can stand in for one that was sent, and an edit changes no number. Only these
        /// entries take part: those of drafts the index was shown to hold as they are, in place of those drafts, and after a wait
        /// those of drafts it holds as they were, which the answer then says.
        /// </summary>
        private sealed class DraftsSettled
        {
            /// <summary>The drafts the index is searched for, by entry id.</summary>
            internal HashSet<string> Held { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>Their entries, by address.</summary>
            internal HashSet<string> Urls { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>What the answer says of drafts that were searched by the text Windows Search read before their last change.</summary>
            internal List<string> AsTheyWere { get; } = new List<string>();
        }

        /// <summary>What a search found that may answer.</summary>
        private sealed class ProvenSearch
        {
            internal IndexSearchResult Index { get; set; } = IndexSearchResult.NotQueried();

            internal SweepInfo? Sweep { get; set; }

            /// <summary>What the index had to answer for: every mailbox, without what Outlook itself gave of one. Null when nothing was searched.</summary>
            internal SearchStanding? ByTheIndex { get; set; }

            /// <summary>The hits among the mail read from Outlook.</summary>
            internal List<ComMailBrief> NewMail { get; set; } = new List<ComMailBrief>();

            /// <summary>All mail that was read from Outlook: an entry of the index can be of one that is not among <see cref="NewMail"/>.</summary>
            internal IReadOnlyList<ComMailBrief> ReadFromOutlook { get; set; } = Array.Empty<ComMailBrief>();

            /// <summary>How many of <see cref="NewMailCheck.WithAttachments"/> the index has not read.</summary>
            internal int NewMailWithAttachments { get; set; }

            /// <summary>See <see cref="NewMailCheck.AttachmentsPassedOver"/>.</summary>
            internal int AttachmentsPassedOver { get; set; }

            /// <summary>See <see cref="NewMailCheck.AttachmentsSoon"/>.</summary>
            internal bool AttachmentsSoon { get; set; }

            /// <summary>
            /// What the answer says of mail in the mailboxes searched that it does not cover: a sentence for each with
            /// <see cref="MailboxStanding.MissingSetAside"/> and for each with <see cref="MailboxToJudge.StillComing"/>, one for all others with
            /// <see cref="MailboxToJudge.ServerDidNotSay"/>, one for <see cref="MailboxToJudge.SyncIssues"/>, one for
            /// <see cref="MailboxToJudge.FiledWithThem"/> and one for <see cref="SearchJudgement.PublicFolders"/>.
            /// </summary>
            internal List<string> StandingApart { get; set; } = new List<string>();

            /// <summary>See <see cref="DraftsSettled.AsTheyWere"/>.</summary>
            internal List<string> AsTheyWere { get; set; } = new List<string>();

            /// <summary>The mails that wait to be sent of which what was read does not say whether they are asked for.</summary>
            internal List<ComMailBrief> WaitingInDoubt { get; set; } = new List<ComMailBrief>();

            /// <summary>See <see cref="MailService.WaitingMailNotRead"/>.</summary>
            internal long? WaitingNotRead { get; set; }

            /// <summary>The folders <see cref="MailboxToJudge.SyncIssues"/> leaves out of a search, by Outlook's id.</summary>
            internal HashSet<string> SyncIssues { get; set; } = new HashSet<string>();

            /// <summary>The mailboxes of which mail can be on the server alone.</summary>
            internal List<MailboxToJudge> WithGaps { get; set; } = new List<MailboxToJudge>();

            /// <summary>What the answer says of those first; null when there are none.</summary>
            internal string? NotOnThisPc { get; set; }

            internal IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

            /// <summary>The mailboxes that were left out and take part again once this search answers (<see cref="GoThrough"/>).</summary>
            internal List<LeftOutMailbox> ComingBack { get; set; } = new List<LeftOutMailbox>();

            /// <summary>Those of them this answer has to name.</summary>
            internal List<string> CameBack { get; } = new List<string>();
        }

        /// <summary>
        /// Runs <paramref name="query"/> where every mail is accounted for, and refuses otherwise. A null query is a mailbox the
        /// index has no place for: that answers only when no mail is there. Outlook is asked once, for new mail and for its
        /// numbers, and once more for the folders in which something came in meanwhile; nothing of it is kept for the next search.
        /// <paramref name="given"/> is what Outlook already gave of one mailbox.
        /// </summary>
        private ProvenSearch Prove(
            SearchRequest request, IndexQuery? query, FolderScopeResolution? folderScope, Func<IReadOnlyCollection<string>, NewMailCheck> checkNewMail,
            GivenByOutlook? given = null)
        {
            SearchStanding? asked = null;
            NewMailCheck? newMail = null;
            try
            {
                return ProveNow(request, query, folderScope, leavingOut => newMail = checkNewMail(leavingOut), given, standing => asked = standing);
            }
            catch (SearchRefusedException refused) when (refused.Refusal.Waits.Count > 0 && asked != null)
            {
                // It is going to wait. A search that is held back is that before it has its caller wait.
                HoldBackOnce(request, asked.Mailboxes.Select(m => m.Compared.Mailbox).Where(m => m.Gaps.Count > 0).ToList(), () => NotOnThisPc(asked, newMail));
                throw;
            }
        }

        /// <summary>The same without a word to a caller that has to wait. <paramref name="judged"/> is told of each comparison.</summary>
        private ProvenSearch ProveNow(
            SearchRequest request, IndexQuery? query, FolderScopeResolution? folderScope, Func<IReadOnlyCollection<string>, NewMailCheck> checkNewMail,
            GivenByOutlook? given,
            Action<SearchStanding> judged)
        {
            SearchCheckScope scope = new SearchCheckScope
            {
                StoreEntryId = request.ScopeStoreEntryId,
                FolderEntryId = request.ScopeFolderEntryId,
                IncludeSubfolders = request.IncludeSubfolders,
            };
            LeftOutHere leftOut = LookAtLeftOut(scope);
            scope.LeavingOut = leftOut.Out.Select(m => m.StoreEntryId).ToList();
            if (scope.StoreEntryId != null && NothingToAnswerFrom(leftOut, given))
            {
                throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]));
            }

            NewMailCheck? newMail = request.IndexOnly ? null : checkNewMail(scope.LeavingOut);

            // A caller that wants the index alone gets no second look at Outlook either.
            bool askedAgain = request.IndexOnly;
            IndexFolderCounts? counts = null;
            OutlookSide? outlook = null;
            for (int round = 1; ; round++)
            {
                scope.NewMail = newMail?.Read;
                SearchStanding standing = Settle(JudgeSearch(scope, SearchIndexTimeoutSeconds, null, null, counts, ref outlook), scope);
                SearchStanding asked = standing;
                judged(asked);
                counts = null;
                if (standing.Judgement.Failure == null && standing.Judgement.Reading.Running && standing.Mailboxes.Count == 0 && leftOut.Out.Count > 0)
                {
                    return NothingToAnswerFrom(leftOut, given)
                        ? throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]))
                        : Answer(
                            request, IndexSearchResult.NotQueried(), newMail, asked, standing, new HashSet<string>(), new DraftsSettled(), leftOut);
                }

                bool noMailbox = standing.Mailboxes.Count == 0;
                standing = WithoutTheGiven(standing, given, scope, leftOut);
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
                        || cannot.Any(m => m.Obstacle != null || m.MailsMissing > SweepPerFolderCap || m.LookedAt != null
                            || m.ReadAgainInSeconds != null || m.UnreadableIn != null)
                        || cannot.All(m => m.Verdict == SearchVerdict.UnreadableMails))
                    {
                        throw SearchRefusalTexts.Of(standing);
                    }

                    // A mail that came in since Outlook was asked shows as missing: these few folders are read once more. One that Windows Search
                    // passed over has been missing for longer than that.
                    askedAgain = true;
                    newMail = checkNewMail(scope.LeavingOut);
                    OutlookSide side = outlook;
                    OrRefuse("Outlook's count per folder", () => CountAgain(side, new HashSet<string>(notComplete, StringComparer.OrdinalIgnoreCase)));
                    continue;
                }

                if (newMail?.Failure != null)
                {
                    // The numbers come out, and they do not show a draft that was changed just now, nor a mail that came while another went.
                    throw SearchRefusalTexts.NewMailCheckFailed(newMail.Failure);
                }

                newMail?.LeaveOut(SyncIssuesOf(asked));
                DraftsSettled drafts = SettleDrafts(newMail, standing, leftOut);
                List<(MailboxStanding Mailbox, FolderVerdict Folder, IReadOnlyList<MissingMailView> Mails)> notInTheIndex = new();
                HashSet<string> alsoInTheIndex = AlsoInTheIndex(newMail, asked, notInTheIndex);
                RefuseWhatIsInDoubt(newMail, alsoInTheIndex, notInTheIndex, drafts, leftOut, standing.Judgement);
                AskForTheirAttachments(newMail, notInTheIndex, leftOut, standing.Judgement);
                if (query == null)
                {
                    MailboxVerdict? held = standing.Mailboxes.Select(m => m.Compared).FirstOrDefault(m => m.Searched.Any(f => f.Held > 0 && f.InOutlook != 0));
                    if (held != null)
                    {
                        throw SearchRefusalTexts.CopiesNotToldApart(held.Mailbox.Name, held.Mailbox.StoreId);
                    }

                    return Answer(request, IndexSearchResult.NotQueried(), newMail, asked, standing, alsoInTheIndex, drafts, leftOut);
                }

                RefuseAnotherCopy(standing, folderScope);
                query.Admits = SearchedPlaces.Of(standing, everywhere: folderScope == null, drafts.Urls).Admits;
                if (query.FolderPathsAnyOf != null || folderScope?.Kind == FolderScopeKind.DelegateFolder)
                {
                    query.FolderPathsAnyOf = FoldersCompared(standing);
                    _index.MakeItFit(query);
                }

                IndexSearchResult found = OrRefuse("the index's answer to the search", () => SearchIndex(query, standing, folderScope));
                IReadOnlyList<StoreScopeInfo> indexStores = outlook!.IndexStores;
                counts = OrRefuse("the index's count per folder", () => CountIndex(indexStores, SearchIndexTimeoutSeconds));
                bool tooMany = found.CandidatesExhausted && found.RowsScanned >= WsSqlBuilder.MaxTop;
                bool stoodStill = SameNumbers(standing, counts);
                if (stoodStill && !found.CandidatesExhausted)
                {
                    return Answer(request, found, newMail, asked, standing, alsoInTheIndex, drafts, leftOut);
                }

                if (tooMany || round >= MostSearchRounds)
                {
                    throw stoodStill ? SearchRefusalTexts.NotAllSifted(tooMany) : SearchRefusalTexts.IndexChanging();
                }
            }
        }

        /// <summary>Whether a mailbox is left out, and it is not the one of which Outlook itself gave what was asked for.</summary>
        private static bool NothingToAnswerFrom(LeftOutHere leftOut, GivenByOutlook? given)
        {
            return leftOut.Out.Count > 0 && !leftOut.IsOut(given?.StoreEntryId);
        }

        /// <summary>The standing with <see cref="GivenByOutlook.WhatIsLeft"/> in the place of the mailbox Outlook read, where that cannot answer.</summary>
        private static SearchStanding WithoutTheGiven(
            SearchStanding standing, GivenByOutlook? given, SearchCheckScope scope, LeftOutHere leftOut)
        {
            // A mailbox that may take part again has to be complete by itself, or it stays left out.
            bool IsGiven(MailboxStanding m) => !m.CanAnswer && !leftOut.IsComingBack(m.Compared.Mailbox.StoreEntryId)
                && string.Equals(m.Compared.Mailbox.StoreEntryId, given!.StoreEntryId, StringComparison.OrdinalIgnoreCase);
            return given == null
                ? standing
                : new SearchStanding(
                    standing.Judgement, standing.Mailboxes.SelectMany(m => IsGiven(m) ? given.WhatIsLeft(m, scope) : new[] { m }).ToList());
        }

        /// <summary>
        /// Asks the index. A folder is counted by the path the index shows for it, and searched by its address, which is quicker. An
        /// address that leads nowhere would be an empty answer beside numbers that come out, so where nothing was found and the
        /// folder holds mail, the address is tried by itself. One that holds nothing at all is given up for the paths that were
        /// counted.
        /// </summary>
        private IndexSearchResult SearchIndex(IndexQuery query, SearchStanding standing, FolderScopeResolution? folderScope)
        {
            IndexSearchResult found = _index.Search(query, SearchIndexTimeoutSeconds);
            MailboxVerdict? searched = folderScope?.RequestedFolder == null || found.RowsScanned > 0
                ? null
                : standing.Mailboxes.Select(m => m.Compared).FirstOrDefault(m => m.Mailbox.IndexStore != null && m.Searched.Any(f => f.Held > 0 && f.InOutlook != 0));
            if (searched == null || _index.FolderScopeHasAnyItem(query.Scope, query.FolderPathsAnyOf, SearchIndexTimeoutSeconds))
            {
                return found;
            }

            query.Scope = searched.Mailbox.IndexStore!.StorePrefix;
            query.FolderPathsAnyOf = FoldersCompared(standing);

            // Without the paths another folder with such an address would count as this one.
            if (query.FolderPathsAnyOf == null || !_index.Fits(query))
            {
                throw SearchRefusalTexts.AddressLeadsNowhere(searched.Mailbox.Name, searched.Mailbox.StoreId, folderScope!.RequestedFolder!);
            }

            return _index.Search(query, SearchIndexTimeoutSeconds);
        }

        /// <summary>
        /// What was found, of the mailboxes as they were <paramref name="asked"/> for; <paramref name="standing"/> is what the index had to
        /// answer of them.
        /// </summary>
        private ProvenSearch Answer(
            SearchRequest request, IndexSearchResult found, NewMailCheck? newMail, SearchStanding asked, SearchStanding standing, HashSet<string> alsoInTheIndex,
            DraftsSettled drafts, LeftOutHere leftOut)
        {
            bool FromOutlook(ComMailBrief mail) => !leftOut.IsOut(mail.StoreId) && !drafts.Held.Contains(mail.EntryId);
            List<ComMailBrief> hits = newMail?.Matching.Where(FromOutlook).ToList() ?? new List<ComMailBrief>();

            // The check read those in "Not searchable", and that did not say whether they match.
            long SetAside(MailboxStanding m) => m.MissingSetAside
                + (newMail?.Doubtful.Count(d => !alsoInTheIndex.Contains(d.EntryId) && StandsApart(m, d.FolderEntryId)) ?? 0);
            return new ProvenSearch
            {
                Index = found,
                Sweep = newMail?.Info,
                ByTheIndex = standing,
                NewMail = hits,
                ReadFromOutlook = newMail?.Seen ?? new List<ComMailBrief>(),
                AsTheyWere = drafts.AsTheyWere,
                WaitingInDoubt = newMail?.Doubtful.Where(m => WaitsToBeSent(m) && FromOutlook(m)).ToList() ?? new List<ComMailBrief>(),
                WaitingNotRead = WaitingMailNotRead(asked, newMail),
                SyncIssues = SyncIssuesOf(asked),
                AttachmentsPassedOver = newMail?.AttachmentsPassedOver ?? 0,
                AttachmentsSoon = newMail?.AttachmentsSoon == true,
                NewMailWithAttachments =
                    newMail?.WithAttachments.Count(m => !WaitsToBeSent(m) && FromOutlook(m) && !alsoInTheIndex.Contains(m.EntryId)) ?? 0,
                StandingApart = asked.Mailboxes
                    .SelectMany(m => new[]
                    {
                        SetAside(m) > 0 ? SearchRefusalTexts.StandingApart(m.Compared.Mailbox.Name, SetAside(m)) : null,
                        m.Compared.Mailbox.StillComing,
                    })
                    .Append(SearchRefusalTexts.ServerDidNotSay(
                        asked.Mailboxes.Select(m => m.Compared.Mailbox).Where(m => m.ServerDidNotSay && m.StillComing == null).Select(m => m.Name).ToList(),
                        _serverCounts.CannotAsk))
                    .Append(SyncIssuesNotSearched(asked))
                    .Concat(asked.Mailboxes
                        .Select(m => m.Compared.Mailbox)
                        .Where(m => m.FiledWithThem.Any())
                        .Select(m => SearchRefusalTexts.NotToldApart(m.Name, m.FiledWithThem.Select(f => f.Path).ToList())))
                    .Append(request.ScopeFolderEntryId != null && asked.Mailboxes.All(m => m.Compared.Mailbox.Folders.All(f => !f.IsMailFolder))
                        ? SearchRefusalTexts.FolderNotForMail
                        : null)
                    .Append(string.IsNullOrWhiteSpace(request.Query) || request.SearchIn == SearchIn.SubjectOnly
                        ? null
                        : SearchRefusalTexts.OnlyTheHeaderIsHere(newMail?.Doubtful.Count(m => m.HeaderOnly == true && FromOutlook(m)) ?? 0))
                    .Append(SearchRefusalTexts.PublicFoldersNotCovered(asked.Judgement.PublicFolders, "searched"))
                    .OfType<string>()
                    .ToList(),
                WithGaps = asked.Mailboxes.Select(m => m.Compared.Mailbox).Where(m => m.Gaps.Count > 0).ToList(),
                NotOnThisPc = NotOnThisPc(asked, newMail),
                ComingBack = leftOut.Back,
                NotSearched = leftOut.Out.Count == 0
                    ? null
                    : leftOut.Out
                        .Select(m => new NotSearchedMailbox { Store = m.Name, StoreId = leftOut.StoreIdOf(m), Reason = m.Reason, Since = m.SinceUtc })
                        .ToList(),
            };
        }

        private static HashSet<string> SyncIssuesOf(SearchStanding standing)
        {
            return new HashSet<string>(
                standing.Mailboxes.SelectMany(m => m.Compared.Mailbox.SyncIssues).Select(f => f.EntryId).OfType<string>(), OutlookIds.OneFolder);
        }

        /// <summary>What the answer says of <see cref="MailboxToJudge.SyncIssues"/>; null when nothing stands there.</summary>
        private static string? SyncIssuesNotSearched(SearchStanding standing)
        {
            List<MailboxToJudge> mailboxes = standing.Mailboxes
                .Select(m => m.Compared.Mailbox)
                .Where(m => m.ItemsInSyncIssues(standing.Judgement.Counts) > 0)
                .ToList();
            return mailboxes.Count == 0
                ? null
                : SearchRefusalTexts.SyncIssuesNotSearched(
                    mailboxes[0].SyncIssues.OrderBy(f => f.Path.Length).First().Path, mailboxes.Select(m => m.Name).ToList(),
                    mailboxes.Sum(m => m.ItemsInSyncIssues(standing.Judgement.Counts)));
        }

        private static bool WaitsToBeSent(ComMailBrief mail) => mail.FolderKind == OutlookComSession.WholeSweptFolderKind;

        /// <summary>
        /// How many mails wait in an Outbox that the check of new mail did not read, by Outlook's own number: all of them where it did
        /// not read the folder, because the search asks the index alone or Outlook did not give it, and those past the most it reads. Null
        /// where Outlook gave no number either.
        /// </summary>
        private static long? WaitingMailNotRead(SearchStanding standing, NewMailCheck? newMail)
        {
            var notWhole = standing.Mailboxes
                .SelectMany(m => m.Compared.Mailbox.Folders)
                .Where(f => f.IsOutbox && newMail?.Read?.CountReadWhole(f.EntryId) == null)
                .ToList();
            return notWhole.Any(f => f.Items == null)
                ? (long?)null
                : notWhole.Sum(f => Math.Max(0, f.Items!.Value
                    - (newMail?.Seen.Count(m => OutlookIds.OneFolder.Equals(m.FolderEntryId, f.EntryId)) ?? 0)));
        }

        /// <summary>
        /// Settles which drafts the index answers for. A draft it holds exactly as it is, by subject, size and last change, was searched
        /// there, and with the text of its attachments, which Outlook does not give. So a Drafts folder is gone over when it has a draft in
        /// doubt, or one whose attachment a word may stand in (<see cref="NewMailCheck.WithAttachments"/>). A draft in doubt that the
        /// index does not hold so is opened. What is left, a draft to more people than
        /// are read among it, stays in doubt until its folder has stood for longer than Windows Search takes to hear of a change. From
        /// then on the search goes for these drafts by what the index has and says so, and refuses for one it has nothing of. Where Outlook did not give Drafts, all of them go by what the index has, and the answer says
        /// so. A mail in the Outbox is never opened, because that can stop it from being sent, and never refused for: the answer says what
        /// of it was searched.
        /// </summary>
        private DraftsSettled SettleDrafts(NewMailCheck? newMail, SearchStanding standing, LeftOutHere leftOut)
        {
            DraftsSettled settled = new DraftsSettled();
            List<string> notRead = standing.Mailboxes
                .Select(m => m.Compared.Mailbox)
                .Where(m => m.StoreEntryId != null && newMail?.DraftsNotRead.Contains(m.StoreEntryId) == true)
                .Select(m => m.Name)
                .ToList();
            if (notRead.Count > 0)
            {
                settled.AsTheyWere.Add(SearchRefusalTexts.DraftsNotRead(notRead));
            }

            int mayOpen = MostDraftsOpened;
            foreach (IGrouping<string?, ComMailBrief> inFolder in (newMail?.Seen ?? new List<ComMailBrief>())
                .Where(m => m.FolderKind == OutlookComSession.DraftsFolderKind && !leftOut.IsOut(m.StoreId))
                .GroupBy(m => m.FolderEntryId, OutlookIds.OneFolder)
                .ToList())
            {
                bool StandsHere(ComMailBrief mail) => OutlookIds.OneFolder.Equals(mail.FolderEntryId, inFolder.Key);
                List<ComMailBrief> doubtful = newMail!.Doubtful.Where(StandsHere).ToList();
                MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault(m => FolderWith(m, inFolder.Key) != null);
                if ((doubtful.Count == 0 && !newMail.WithAttachments.Any(StandsHere)) || mailbox?.Compared.Mailbox.IndexStore == null)
                {
                    continue;
                }

                FolderVerdict folder = FolderWith(mailbox, inFolder.Key)!;
                ComMailBrief first = inFolder.First();
                List<ComFolderRow> mails = inFolder
                    .Select(m => new ComFolderRow(m.EntryId, m.Subject, m.MessageClass, m.SizeBytes, null, m.ChangedTime))
                    .ToList();
                IReadOnlyList<IndexFolderRow> entries = OrRefuse(
                    "the index's list of the mails in '" + folder.Path + "'", () => EntriesOf(mailbox, folder));
                IReadOnlyDictionary<string, string> held = MissingMails.Unchanged(mails, entries);
                void GoByTheIndex(IEnumerable<string> entryIds, IEnumerable<string> urls)
                {
                    settled.Held.UnionWith(entryIds);
                    settled.Urls.UnionWith(urls);
                }

                GoByTheIndex(held.Keys, held.Values);
                List<ComMailBrief> left = doubtful.Where(m => !held.ContainsKey(m.EntryId)).ToList();
                if (left.Count > 0 && left.Count <= mayOpen)
                {
                    mayOpen -= left.Count;
                    IReadOnlyList<ComMailBrief> opened = OrRefuse("Outlook's text of the drafts in '" + first.StoreDisplayName + "'", () => _gateway.Run(s => s.ReadDrafts(
                        inFolder.Key!, first.StoreId!, first.StoreDisplayName, first.FolderPath, left.Select(m => m.EntryId).ToList())));
                    var ids = new HashSet<string>(opened.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                    NewMailCheck sifted = newMail.Sift!(opened);
                    newMail.Doubtful.RemoveAll(m => ids.Contains(m.EntryId));
                    newMail.Doubtful.AddRange(sifted.Doubtful);
                    newMail.WithAttachments.RemoveAll(m => ids.Contains(m.EntryId));
                    newMail.WithAttachments.AddRange(sifted.WithAttachments);
                    newMail.Matching.AddRange(sifted.Matching);
                    left = left.Where(m => !ids.Contains(m.EntryId)).Concat(sifted.Doubtful).ToList();
                }

                DateTime now = SearchCheckClock();
                TimeSpan stood = StandsFor(standing.Judgement, "as they are\0" + LookKeyOf(mailbox.Compared.Mailbox, folder), mails.Count, held.Count, left.Count, now);
                if (left.Count == 0 || stood < DifferenceWatch.AnnouncementTime)
                {
                    continue;
                }

                MissingMailsResult pairs = MissingMails.Pair(mails, entries.Select(e => new IndexFolderRow(e.Subject, e.Size, null, e.ModifiedUtc, e.ItemUrl)).ToList());
                var missing = new HashSet<string>(pairs.Missing.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                if (left.Any(m => missing.Contains(m.EntryId)))
                {
                    Func<string, string?> address = AddressesIn(mailbox.Compared.Mailbox, folder.IndexPath, mails, pairs.Missing, entries);
                    string path = mailbox.Compared.Mailbox.PathOf(inFolder.Key!, folder.Path);
                    List<MissingMailView> passedOver = pairs.Missing.Select(m => DescribeMissing(m, inFolder.Key!, path, address(m.EntryId))).ToList();
                    throw NotInTheIndex(standing.Judgement, mailbox, folder, passedOver, stood, mailToSend: true, now);
                }

                var gone = new HashSet<string>(pairs.LeftoverEntries.Select(e => e.ItemUrl).OfType<string>(), StringComparer.OrdinalIgnoreCase);

                // These mails alone: what Outlook showed of the others is newer than what the index has of them.
                GoByTheIndex(
                    left.Select(m => m.EntryId).ToList(),
                    entries.Where(e => left.Any(m => MissingMails.SameSubject(m.Subject, e))).Select(e => e.ItemUrl).OfType<string>().Where(url => !gone.Contains(url)).ToList());
                settled.AsTheyWere.Add(SearchRefusalTexts.SearchedAsTheyWere(left.Count, folder.Path, mailbox.Compared.Mailbox.Name));
            }

            return settled;
        }

        /// <summary>
        /// The new mail of which the index has an entry as well, by entry id: it was searched there, as far as Windows Search read it. An
        /// entry can lack the words of the mail or of an attachment, and nothing in it says so. Looked up for the folders with a mail that
        /// matters for. Equal numbers do not say it, because a mail can have come in while another went. The others of those folders are put into
        /// <paramref name="notInTheIndex"/>.
        /// </summary>
        private HashSet<string> AlsoInTheIndex(
            NewMailCheck? newMail, SearchStanding standing,
            List<(MailboxStanding Mailbox, FolderVerdict Folder, IReadOnlyList<MissingMailView> Mails)>? notInTheIndex = null)
        {
            var held = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (newMail == null)
            {
                return held;
            }

            var folders = new HashSet<string?>(
                newMail.Doubtful.Concat(newMail.WithAttachments).Where(m => !OutlookComSession.IsReadWhole(m.FolderKind)).Select(m => m.FolderEntryId),
                OutlookIds.OneFolder);
            foreach (IGrouping<string?, ComMailBrief> inFolder in newMail.Seen
                .Where(m => folders.Contains(m.FolderEntryId))
                .GroupBy(m => m.FolderEntryId, OutlookIds.OneFolder))
            {
                MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault(m => FolderWith(m, inFolder.Key) != null);
                if (mailbox?.Compared.Mailbox.IndexStore == null)
                {
                    continue;
                }

                FolderVerdict folder = FolderWith(mailbox, inFolder.Key)!;
                List<ComFolderRow> mails = inFolder
                    .Select(m => new ComFolderRow(m.EntryId, m.Subject, m.MessageClass, m.SizeBytes, m.ReceivedTime, null))
                    .ToList();

                // The two sides round a fraction of a second their own way. A mail without a time pairs with an entry without one, and
                // that stands in no period: then the whole folder is asked for.
                Arrivals? from = mails.Any(m => m.ReceivedUtc == null) ? null : Arrivals.Since(mails.Min(m => m.ReceivedUtc!.Value).AddSeconds(-1));
                IReadOnlyList<IndexFolderRow> entries = OrRefuse(
                    "the index's list of the new mails in '" + folder.Path + "'",
                    () => EntriesOf(mailbox, folder, from));
                IReadOnlyList<ComFolderRow> missing = MissingMails.Pair(mails, entries).Missing;
                held.UnionWith(mails.Select(m => m.EntryId));
                held.ExceptWith(missing.Select(m => m.EntryId));
                if (notInTheIndex != null && missing.Count > 0)
                {
                    Func<string, string?> address = AddressesIn(mailbox.Compared.Mailbox, folder.IndexPath, mails, missing, entries);
                    string path = mailbox.Compared.Mailbox.PathOf(inFolder.Key!, folder.Path);
                    notInTheIndex.Add((mailbox, folder, missing.Select(m => DescribeMissing(m, inFolder.Key!, path, address(m.EntryId))).ToList()));
                }
            }

            return held;
        }

        /// <summary>
        /// The entries of a folder that can be hits. One that is known as left over is none (<see cref="SearchedPlaces"/>), so no mail was searched by it:
        /// it can be of the very same mail, from before that was moved out and back.
        /// </summary>
        private IReadOnlyList<IndexFolderRow> EntriesOf(MailboxStanding mailbox, FolderVerdict folder, Arrivals? arrived = null)
        {
            var leftOver = new HashSet<string>(mailbox.LeftoverUrls, StringComparer.OrdinalIgnoreCase);
            return ReadIndexFolder(
                    mailbox.Compared.Mailbox.IndexStore!, folder.IndexPath, arrived == null ? SecondsToReadAFolder(folder.Held) : SearchIndexTimeoutSeconds, arrived)
                .Where(e => e.ItemUrl == null || !leftOver.Contains(e.ItemUrl))
                .ToList();
        }

        private static FolderVerdict? FolderWith(MailboxStanding mailbox, string? folderEntryId)
        {
            return folderEntryId == null
                ? null
                : mailbox.Compared.Searched.FirstOrDefault(f => f.FolderEntryIds.Contains(folderEntryId, OutlookIds.OneFolder));
        }

        /// <summary>Whether what is new in this folder makes no search refuse: <see cref="MailboxVerdict.SetAside"/>.</summary>
        private static bool StandsApart(MailboxStanding mailbox, string? folderEntryId)
        {
            return FolderWith(mailbox, folderEntryId) is FolderVerdict folder && mailbox.Compared.SetAside.Contains(folder);
        }

        /// <summary>
        /// How long these two numbers have been what they are, while Windows Search was done, or while it came to what Outlook announced
        /// (<see cref="ComesToThem"/>).
        /// </summary>
        private TimeSpan StandsFor(SearchJudgement judged, string what, long inOutlook, long inIndex, int mails, DateTime now)
        {
            return _differences.StoodFor(judged.Reading.ProcessId + "\0" + what, inOutlook, inIndex, ComesToThem(judged, mails), now);
        }

        /// <summary>
        /// The refusal for mails of one folder that were read from Outlook and are not in the index, the last of them for
        /// <paramref name="missingFor"/>: Windows Search is asked to read them again, and they are called unreadable when that did not help.
        /// </summary>
        private SearchRefusedException NotInTheIndex(
            SearchJudgement judged, MailboxStanding mailbox, FolderVerdict folder, IReadOnlyList<MissingMailView> mails, TimeSpan missingFor, bool mailToSend, DateTime now)
        {
            int? readAgain = null;
            TimeSpan? unreadableIn = null;
            SearchVerdict verdict = AskToReadAgain(mails, m => DateTime.MinValue, judged, now)
                ? AfterReadingAgain(mails, missingFor, now, judged, now, out readAgain, out unreadableIn)
                : SearchVerdict.Behind;
            MailboxStanding cannot = new MailboxStanding(
                mailbox.Compared, verdict, folder,
                new MissingMailsView
                {
                    Folder = folder.Path, Store = mailbox.Compared.Mailbox.Name, InOutlook = (int)(folder.InOutlook ?? 0), InIndex = (int)folder.Held, Missing = mails,
                },
                SearchRemedies.For(verdict, null, judged.Windows, mailToSend))
            {
                MailsMissing = mails.Count,
                FolderMissing = mails.Count,
                FoldersNotComplete = folder.FolderEntryIds,
                ReadAgainInSeconds = readAgain,
                UnreadableIn = unreadableIn,
            };
            return SearchRefusalTexts.Of(new SearchStanding(judged, new[] { cannot }));
        }

        /// <summary>
        /// Refuses for new mail that does not show whether the search is after it (<see cref="NewMailCheck.Doubtful"/>), unless the index
        /// has searched it. Never for a mail that waits to be sent, nor for one in "Not searchable". One that the index still lacks after the time a change
        /// takes goes the way of every mail Windows Search passed over: without that it would refuse for ever, and nothing would help.
        /// </summary>
        private void RefuseWhatIsInDoubt(
            NewMailCheck? newMail, HashSet<string> alsoInTheIndex,
            IReadOnlyList<(MailboxStanding Mailbox, FolderVerdict Folder, IReadOnlyList<MissingMailView> Mails)> notInTheIndex, DraftsSettled drafts,
            LeftOutHere leftOut, SearchJudgement judged)
        {
            bool Searched(ComMailBrief mail) => alsoInTheIndex.Contains(mail.EntryId) || drafts.Held.Contains(mail.EntryId);
            List<IGrouping<string, ComMailBrief>> folders = (newMail?.Doubtful ?? new List<ComMailBrief>())
                .Where(m => !WaitsToBeSent(m) && !leftOut.IsOut(m.StoreId) && !Searched(m) && !notInTheIndex.Any(n => StandsApart(n.Mailbox, m.FolderEntryId)))
                .GroupBy(m => m.FolderEntryId ?? string.Empty, OutlookIds.OneFolder)
                .ToList();
            DateTime now = SearchCheckClock();
            foreach (IGrouping<string, ComMailBrief> inFolder in folders)
            {
                (MailboxStanding? mailbox, FolderVerdict folder, IReadOnlyList<MissingMailView> read) =
                    notInTheIndex.FirstOrDefault(n => n.Folder.FolderEntryIds.Contains(inFolder.Key, OutlookIds.OneFolder));
                var inDoubt = new HashSet<string>(inFolder.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                List<MissingMailView> mails = mailbox == null ? new List<MissingMailView>() : read.Where(m => inDoubt.Contains(m.EntryId)).ToList();

                TimeSpan stood = mails.Count == 0 ? TimeSpan.Zero : mails.Min(m => LackedFor(m, mails.Count, judged, now));
                if (stood >= DifferenceWatch.AnnouncementTime && ComesToThem(judged, mails.Count))
                {
                    _lackedNewMail[inFolder.Key] = now - stood;
                    throw NotInTheIndex(judged, mailbox!, folder, mails, stood, MayHoldMailToSend(folder, mails), now);
                }
            }

            if (folders.Count > 0)
            {
                ComMailBrief first = folders[0].First();
                throw SearchRefusalTexts.NewMailNotRead(
                    first.StoreDisplayName, StoreIdForEntries(first.StoreId, null), first.FolderPath ?? first.FolderName,
                    OutlookIds.FolderIdFromEntryId(first.FolderEntryId), folders[0].Count());
            }
        }

        /// <summary>
        /// Has Windows Search read new mail again that it passed over and that has an attachment in which a word may stand: that text is searched nowhere
        /// but in the index. The search answers and names it all the same, since what Outlook gave of the mail was searched, and once newer mail came
        /// into the mailbox it is missing like any other.
        /// </summary>
        private void AskForTheirAttachments(
            NewMailCheck? newMail, IReadOnlyList<(MailboxStanding Mailbox, FolderVerdict Folder, IReadOnlyList<MissingMailView> Mails)> notInTheIndex,
            LeftOutHere leftOut, SearchJudgement judged)
        {
            if (newMail == null)
            {
                return;
            }

            var with = new HashSet<string>(newMail.WithAttachments.Where(m => !leftOut.IsOut(m.StoreId)).Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
            List<MissingMailView> mails = notInTheIndex
                .Where(n => !n.Mailbox.Compared.SetAside.Contains(n.Folder))
                .SelectMany(n => n.Mails)
                .Where(m => with.Contains(m.EntryId))
                .ToList();
            DateTime now = SearchCheckClock();
            List<MissingMailView> passedOver = mails.Where(m => LackedFor(m, mails.Count, judged, now) >= DifferenceWatch.AnnouncementTime).ToList();
            if (passedOver.Count > 0 && ComesToThem(judged, passedOver.Count))
            {
                AskToReadAgain(passedOver, _ => DateTime.MinValue, judged, now);
                newMail.AttachmentsPassedOver = passedOver.Count(m => _readAgain.AskedUtc(new[] { m }, judged.Reading.ProcessId) != null);
            }

            // More that waits before them than comes in together, or one that goes through everything it holds: nobody knows for how long then.
            newMail.AttachmentsSoon = passedOver.Count == 0 && ComesToThem(judged, mails.Count) && judged.Reading.Waiting <= SearchPatience.FewMails;
        }

        /// <summary>
        /// How long the index has lacked this new mail, one of <paramref name="mails"/>. Each has its own time: mail goes on coming in beside it. One
        /// that Windows Search was asked for before was missing long enough.
        /// </summary>
        private TimeSpan LackedFor(MissingMailView mail, int mails, SearchJudgement judged, DateTime now)
        {
            return _readAgain.AskedUtc(new[] { mail }, judged.Reading.ProcessId) is DateTime asked
                ? now - asked + DifferenceWatch.AnnouncementTime
                : StandsFor(judged, "new mail\0" + mail.EntryId, 1, 0, mails, now);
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
        /// The very folders that were compared, as the index writes them. Null, the whole mailbox, when one statement cannot name
        /// them all; what stands elsewhere is no hit then either.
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
            return standing.Mailboxes
                .Select(m => m.Compared)
                .Where(m => m.Mailbox.IndexStore != null)
                .All(m => !now.IsCut(m.Mailbox.IndexStore!) && m.Searched.All(f => now.CountOf(m.Mailbox.IndexStore!, f.IndexPath) == f.Held));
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

        // ------------------------------------------------------------------ mailboxes left out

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
                    StoreEntryId = mark.StoreEntryId, Name = store.DisplayName, Reason = mark.Reason, SinceUtc = mark.SinceUtc,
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
        /// A mailbox that did not open goes by its place. Where one stands there now that opens, it is searched like any other and
        /// the mark goes. The answer says nothing of that: it can be the mailbox that was away, or one that was never away and moved
        /// up in the list, and nothing tells which.
        /// </summary>
        private void ForgetPlacesThatOpen(IReadOnlyList<LeftOutMailbox> marks, IReadOnlyList<ComStoreDetail> open)
        {
            foreach (LeftOutMailbox mark in marks.Where(m =>
                UnopenedMailbox.PlaceOf(m.StoreEntryId) is int place && open.Any(s => s.ProfilePosition == place && s.OpenFailure == null)))
            {
                LeftOut.TakeBack(mark.StoreEntryId);
            }
        }

        /// <summary>
        /// The mailboxes left out that this search would cover, and which of them can be searched again: the cheap look first,
        /// whether anything is known to stand against it, and the comparison of its folders only when nothing is. One whose older mail
        /// may still be coming stays out: each pause of the download looks complete, and between two of them it would make every search
        /// over everything refuse. It names the mailbox of <paramref name="scope"/> where only its folder is known.
        /// </summary>
        private LeftOutHere LookAtLeftOut(SearchCheckScope scope)
        {
            LeftOutHere here = new LeftOutHere();
            IReadOnlyList<LeftOutMailbox> marks = LeftOut.Read();
            if (marks.Count == 0)
            {
                return here;
            }

            IReadOnlyList<ComStoreDetail> open = WithUnopenedByPlace(OrRefuse("Outlook's list of mailboxes", () => AskOutlook(GetStoreListing, null)));
            if (scope.StoreEntryId == null && scope.FolderEntryId != null)
            {
                scope.StoreEntryId = OrRefuse("Outlook's mailbox of the folder", () => StoreEntryIdOfFolder(scope.FolderEntryId, null, open));
            }

            ForgetPlacesThatOpen(marks, open);
            var covered = marks
                .Select(mark => (Mark: mark, Store: StoreWithEntryId(open, mark.StoreEntryId)))
                .Where(m => m.Store != null && (scope.StoreEntryId == null || string.Equals(m.Mark.StoreEntryId, scope.StoreEntryId, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            if (covered.Count == 0)
            {
                return here;
            }

            SearchCheckScope theirs = new SearchCheckScope
            {
                Only = covered.Select(m => m.Mark.StoreEntryId).ToList(), ObstaclesFirst = true, Looks = MailByMail.OnceForTheNumbers,
            };
            SearchStanding standing = Settle(JudgeSearch(theirs), theirs);
            foreach ((LeftOutMailbox mark, ComStoreDetail? store) in covered)
            {
                // That it downloads headers only is what Outlook says while it is connected, and only then.
                here.Add(mark, store!, standing.Mailboxes.Any(m =>
                    m.CanAnswer && m.Compared.Mailbox.StillComing == null && !m.Compared.Mailbox.Gaps.Contains(MailboxObstacle.NotAllHereYet)
                    && !(mark.Reason == SearchRemedies.HeadersOnly && m.Compared.Mailbox.Gaps.Contains(MailboxObstacle.NotConnected))
                    && string.Equals(m.Compared.Mailbox.StoreEntryId, mark.StoreEntryId, StringComparison.OrdinalIgnoreCase)));
            }

            return here;
        }
    }
}
