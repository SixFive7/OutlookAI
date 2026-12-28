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

        /// <summary>
        /// The most drafts one search opens, of which neither the beginning of their text nor the index can say whether they are
        /// hits. One takes some 15 ms, so this is less than half a second.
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

            /// <summary>Outlook's numbers per folder, which are used again with the check itself; null when it read nothing.</summary>
            internal CountedFolders? Counted { get; set; }

            /// <summary>Every mail it read in the search's scope.</summary>
            internal List<ComMailBrief> Seen { get; } = new List<ComMailBrief>();

            /// <summary>Those the search is after.</summary>
            internal List<ComMailBrief> Matching { get; } = new List<ComMailBrief>();

            /// <summary>
            /// Those of which that cannot be said, because the part that was read does not match and was not all of it. They are
            /// the index's to find, and the search refuses where the index does not hold them yet.
            /// </summary>
            internal List<ComMailBrief> Doubtful { get; } = new List<ComMailBrief>();

            /// <summary>
            /// Drops what it read in "Sync Issues": a check that starts at the top of a mailbox by its folder id reads that too,
            /// and knows a folder by its name only.
            /// </summary>
            internal void LeaveOutSyncIssues(SearchStanding standing)
            {
                var folders = new HashSet<string>(
                    standing.Mailboxes.SelectMany(m => m.Compared.Mailbox.SyncIssues).Select(f => f.EntryId).OfType<string>(), StringComparer.OrdinalIgnoreCase);
                foreach (List<ComMailBrief> mails in new[] { Matching, Doubtful, Seen })
                {
                    mails.RemoveAll(m => m.FolderEntryId != null && folders.Contains(m.FolderEntryId));
                }
            }

            /// <summary>Looks at mails that were opened as the check looks at those it read; null when it read nothing.</summary>
            internal Func<IReadOnlyList<ComMailBrief>, NewMailCheck>? Sift { get; set; }
        }

        /// <summary>What Outlook itself gave of one mailbox, which the index then need not hold: a mail's own conversation, for thread.</summary>
        private sealed class GivenByOutlook
        {
            internal GivenByOutlook(string? storeEntryId, Func<MailboxStanding, SearchCheckScope, NewMailCheck?, IReadOnlyList<MailboxStanding>> whatIsLeft)
            {
                StoreEntryId = storeEntryId;
                WhatIsLeft = whatIsLeft;
            }

            internal string? StoreEntryId { get; }

            /// <summary>
            /// What stays the index's to answer of that mailbox when it cannot answer for all of it: the folders Outlook did not
            /// give, or the mailbox as it was. It is told the scope the mailbox was judged by, whose numbers it uses again.
            /// </summary>
            internal Func<MailboxStanding, SearchCheckScope, NewMailCheck?, IReadOnlyList<MailboxStanding>> WhatIsLeft { get; }
        }

        /// <summary>
        /// What was settled of the Outbox and Drafts, which the check read whole. The search has Outlook's mail there and nothing
        /// of the index's, whatever the numbers: a draft that was made can stand in for one that was sent, and an edit changes no
        /// number. Only the entries of mails the index was shown to hold as they are take part, in place of those mails.
        /// </summary>
        private sealed class FoldersReadWhole
        {
            /// <summary>The mails the index is searched for, by entry id.</summary>
            internal HashSet<string> Held { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>Their entries, by address.</summary>
            internal HashSet<string> Urls { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>Those among them that are in an Outbox.</summary>
            internal HashSet<string> OutboxUrls { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>What the answer says of mails that were searched by the text Windows Search read before their last change.</summary>
            internal List<string> AsTheyWere { get; } = new List<string>();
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

            /// <summary>See <see cref="FoldersReadWhole.AsTheyWere"/>.</summary>
            internal List<string> AsTheyWere { get; set; } = new List<string>();

            /// <summary>Whether a hit is waiting in an Outbox to be sent.</summary>
            internal bool HitsInTheOutbox { get; set; }

            internal IReadOnlyList<NotSearchedMailbox>? NotSearched { get; set; }

            /// <summary>The mailboxes that were left out and take part again from this search on.</summary>
            internal List<string> CameBack { get; } = new List<string>();
        }

        /// <summary>
        /// Runs <paramref name="query"/> where every mail is accounted for, and refuses otherwise. A null query is a mailbox the
        /// index has no place for: that answers only when no mail is there. <paramref name="checkNewMail"/> is told whether it
        /// has to look anew, and <paramref name="given"/> is what Outlook already gave of one mailbox.
        /// <para>
        /// What Outlook gave in the last ten seconds, new mail and numbers alike, is good enough for an answer and never for a
        /// refusal: where it does not come out, Outlook is asked again, all of it, and that decides.
        /// </para>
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
            if (scope.StoreEntryId != null && NothingToAnswerFrom(leftOut, given))
            {
                throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]));
            }

            NewMailCheck? newMail = request.IndexOnly ? null : checkNewMail(false);
            if (newMail?.Info.Cached == true)
            {
                try
                {
                    scope.Looks = MailByMail.Not;
                    return Prove(request, query, folderScope, checkNewMail, given, scope, leftOut, newMail);
                }
                catch (SearchRefusedException old) when (SearchRefusalTexts.GoesByNumbers(old.Refusal))
                {
                    newMail = checkNewMail(true);
                }
            }

            scope.Looks = MailByMail.ForASearch;
            return Prove(request, query, folderScope, checkNewMail, given, scope, leftOut, newMail);
        }

        private ProvenSearch Prove(
            SearchRequest request, IndexQuery? query, FolderScopeResolution? folderScope, Func<bool, NewMailCheck> checkNewMail,
            GivenByOutlook? given, SearchCheckScope scope, LeftOutHere leftOut, NewMailCheck? newMail)
        {
            // An attachment is matched by the index alone, and so is everything when the caller wants the index alone. What is
            // some seconds old is not asked for again in part.
            bool askedAgain = request.IndexOnly || request.AttachmentHitsOnly || scope.Looks == MailByMail.Not;
            IndexFolderCounts? counts = null;
            OutlookSide? outlook = null;
            for (int round = 1; ; round++)
            {
                scope.NewMail = newMail?.Read;
                scope.Counted = newMail?.Counted;
                SearchStanding standing = Settle(JudgeSearch(scope, SearchIndexTimeoutSeconds, null, null, counts, ref outlook), scope);
                counts = null;
                if (standing.Judgement.Failure == null && standing.Judgement.Reading.Running && standing.Mailboxes.Count == 0 && leftOut.Out.Count > 0)
                {
                    return NothingToAnswerFrom(leftOut, given)
                        ? throw SearchRefusalTexts.LeftOut(leftOut.Out, leftOut.StoreIdOf(leftOut.Out[0]))
                        : Answer(
                            request, IndexSearchResult.NotQueried(), newMail, standing, new HashSet<string>(), new FoldersReadWhole(), leftOut);
                }

                bool noMailbox = standing.Mailboxes.Count == 0;
                standing = WithoutTheGiven(standing, given, scope, newMail, leftOut);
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
                        || cannot.Any(m => m.Compared.Mailbox.Obstacles.Count > 0 || m.MailsMissing > SweepPerFolderCap || m.LookedAtInSeconds != null))
                    {
                        throw SearchRefusalTexts.Of(standing);
                    }

                    // A mail that came in since Outlook was asked shows as missing: these few folders are read once more.
                    askedAgain = true;
                    CountedFolders? before = scope.Counted;
                    newMail = checkNewMail(true);
                    OutlookSide side = outlook;
                    IReadOnlyDictionary<string, long?> fresh = OrRefuse(
                        "Outlook's count per folder", () => CountAgain(side, new HashSet<string>(notComplete, StringComparer.OrdinalIgnoreCase)));
                    if (before != null)
                    {
                        newMail.Counted?.TakeOver(before, fresh);
                    }

                    continue;
                }

                newMail?.LeaveOutSyncIssues(standing);
                var heldWhole = new HashSet<string>(standing.Mailboxes.SelectMany(m => m.HeldWhole), StringComparer.OrdinalIgnoreCase);
                FoldersReadWhole readWhole = SettleFoldersReadWhole(newMail, standing, leftOut);
                RefuseWhatIsInDoubt(newMail, heldWhole, readWhole, leftOut);
                if (query == null)
                {
                    MailboxVerdict? held = standing.Mailboxes.Select(m => m.Compared).FirstOrDefault(m => m.Folders.Any(f => f.Held > 0 && f.InOutlook != 0));
                    if (held != null)
                    {
                        throw SearchRefusalTexts.CopiesNotToldApart(held.Mailbox.Name, held.Mailbox.StoreId);
                    }

                    return Answer(request, IndexSearchResult.NotQueried(), newMail, standing, heldWhole, readWhole, leftOut);
                }

                RefuseAnotherCopy(standing, folderScope);
                query.Admits = SearchedPlaces.Of(standing, everywhere: folderScope == null, readWhole.Urls).Admits;
                if (query.FolderPathsAnyOf != null)
                {
                    query.FolderPathsAnyOf = FoldersCompared(standing);
                }

                IndexSearchResult found = OrRefuse("the index's answer to the search", () => SearchIndex(query, standing, folderScope));
                IReadOnlyList<StoreScopeInfo> indexStores = outlook!.IndexStores;
                counts = OrRefuse("the index's count per folder", () => CountIndex(indexStores, SearchIndexTimeoutSeconds));
                bool tooMany = found.CandidatesExhausted && found.RowsScanned >= WsSqlBuilder.MaxTop;
                bool stoodStill = SameNumbers(standing, counts);
                if (stoodStill && !found.CandidatesExhausted)
                {
                    return Answer(request, found, newMail, standing, heldWhole, readWhole, leftOut);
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
            SearchStanding standing, GivenByOutlook? given, SearchCheckScope scope, NewMailCheck? newMail, LeftOutHere leftOut)
        {
            // A mailbox that may take part again has to be complete by itself, or it stays left out.
            bool IsGiven(MailboxStanding m) => !m.CanAnswer && !leftOut.IsComingBack(m.Compared.Mailbox.StoreEntryId)
                && string.Equals(m.Compared.Mailbox.StoreEntryId, given!.StoreEntryId, StringComparison.OrdinalIgnoreCase);
            return given == null
                ? standing
                : new SearchStanding(
                    standing.Judgement, standing.Mailboxes.SelectMany(m => IsGiven(m) ? given.WhatIsLeft(m, scope, newMail) : new[] { m }).ToList());
        }

        /// <summary>
        /// Asks the index. A folder is counted by the path the index shows for it, and searched by its address, which is quicker. An
        /// address that leads nowhere would be an empty answer beside numbers that come out, so where nothing was found and the
        /// folder holds mail, the address is tried by itself. One that holds nothing at all is given up for the paths that were
        /// counted.
        /// </summary>
        private IndexSearchResult SearchIndex(IndexQuery query, SearchStanding standing, FolderScopeResolution? folderScope)
        {
            IndexSearchResult found = _index.Value.Search(query, SearchIndexTimeoutSeconds);
            MailboxVerdict? searched = folderScope?.RequestedFolder == null || found.RowsScanned > 0
                ? null
                : standing.Mailboxes.Select(m => m.Compared).FirstOrDefault(m => m.Mailbox.IndexStore != null && m.Folders.Any(f => f.Held > 0 && f.InOutlook != 0));
            if (searched == null || _index.Value.FolderScopeHasAnyItem(query.Scope, query.FolderPathsAnyOf, SearchIndexTimeoutSeconds))
            {
                return found;
            }

            IReadOnlyList<string>? paths = FoldersCompared(standing);
            if (paths == null)
            {
                throw SearchRefusalTexts.AddressLeadsNowhere(searched.Mailbox.Name, searched.Mailbox.StoreId, folderScope!.RequestedFolder!);
            }

            query.Scope = searched.Mailbox.IndexStore!.StorePrefix;
            query.FolderPathsAnyOf = paths;
            return _index.Value.Search(query, SearchIndexTimeoutSeconds);
        }

        private ProvenSearch Answer(
            SearchRequest request, IndexSearchResult found, NewMailCheck? newMail, SearchStanding standing, HashSet<string> heldWhole,
            FoldersReadWhole readWhole, LeftOutHere leftOut)
        {
            bool FromOutlook(ComMailBrief mail) => !leftOut.IsOut(mail.StoreId) && !readWhole.Held.Contains(mail.EntryId);
            List<ComMailBrief> hits = newMail?.Matching.Where(FromOutlook).ToList() ?? new List<ComMailBrief>();
            foreach (IndexHit waiting in found.Hits.Where(h => readWhole.OutboxUrls.Contains(h.ParentItemUrl ?? h.ItemUrl)))
            {
                waiting.FolderKind = OutlookComSession.WholeSweptFolderKind;
            }

            ProvenSearch answer = new ProvenSearch
            {
                Index = found,
                Sweep = newMail?.Info,
                HeldWhole = heldWhole,
                NewMail = hits,
                AsTheyWere = readWhole.AsTheyWere,
                HitsInTheOutbox = hits.Select(m => m.FolderKind).Concat(found.Hits.Select(h => h.FolderKind)).Contains(OutlookComSession.WholeSweptFolderKind),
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
            answer.CameBack.AddRange(leftOut.Back.Where(m => LeftOut.TakeBack(m.StoreEntryId)).Select(m => m.Name).Distinct(StringComparer.OrdinalIgnoreCase));
            LookAtTheOthers(standing);
            return answer;
        }

        /// <summary>
        /// Settles what the check could not tell of mails in the Outbox and in Drafts. First by the index: a mail it holds exactly
        /// as it is, by subject, size and last change, was searched there. Then by the draft itself, which is opened; a mail in
        /// the Outbox never is, because that can stop it from being sent. What is left stays in doubt until Windows Search has
        /// been idle for longer than it takes to hear of a change. From then on the index has them as well as it ever will: the
        /// search goes by what it has and says so, and refuses for a mail it has nothing of.
        /// </summary>
        private FoldersReadWhole SettleFoldersReadWhole(NewMailCheck? newMail, SearchStanding standing, LeftOutHere leftOut)
        {
            FoldersReadWhole settled = new FoldersReadWhole();
            int mayOpen = MostDraftsOpened;
            foreach (IGrouping<string?, ComMailBrief> doubtful in (newMail?.Doubtful ?? new List<ComMailBrief>())
                .Where(m => OutlookComSession.IsReadWhole(m.FolderKind) && !leftOut.IsOut(m.StoreId))
                .GroupBy(m => m.FolderEntryId, StringComparer.OrdinalIgnoreCase)
                .ToList())
            {
                MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault(m => FolderWith(m, doubtful.Key) != null);
                if (mailbox?.Compared.Mailbox.IndexStore == null)
                {
                    continue;
                }

                FolderVerdict folder = FolderWith(mailbox, doubtful.Key)!;
                ComMailBrief first = doubtful.First();
                bool outbox = first.FolderKind == OutlookComSession.WholeSweptFolderKind;
                List<ComFolderRow> mails = newMail!.Seen
                    .Where(m => string.Equals(m.FolderEntryId, doubtful.Key, StringComparison.OrdinalIgnoreCase))
                    .Select(m => new ComFolderRow(m.EntryId, m.Subject, m.MessageClass, m.SizeBytes, null, ToUtc(m.ReceivedTime)))
                    .ToList();
                IReadOnlyList<IndexFolderRow> entries = OrRefuse(
                    "the index's list of the mails in '" + folder.Path + "'", () => ReadIndexFolder(mailbox.Compared.Mailbox.IndexStore!, folder.IndexPath));
                IReadOnlyDictionary<string, string> held = MissingMails.Unchanged(mails, entries);
                void GoByTheIndex(IEnumerable<string> entryIds, IEnumerable<string> urls)
                {
                    settled.Held.UnionWith(entryIds);
                    settled.Urls.UnionWith(urls);
                    if (outbox)
                    {
                        settled.OutboxUrls.UnionWith(urls);
                    }
                }

                GoByTheIndex(held.Keys, held.Values);
                List<ComMailBrief> left = doubtful.Where(m => !held.ContainsKey(m.EntryId)).ToList();
                if (!outbox && left.Count > 0 && left.Count <= mayOpen)
                {
                    mayOpen -= left.Count;
                    IReadOnlyList<ComMailBrief> opened = OrRefuse("Outlook's text of the drafts in '" + first.StoreDisplayName + "'", () => _gateway.Run(s => s.ReadDrafts(
                        doubtful.Key!, first.StoreId!, first.StoreDisplayName, first.FolderPath, left.Select(m => m.EntryId).ToList())));
                    var ids = new HashSet<string>(opened.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                    NewMailCheck sifted = newMail.Sift!(opened);
                    newMail.Doubtful.RemoveAll(m => ids.Contains(m.EntryId));
                    newMail.Doubtful.AddRange(sifted.Doubtful);
                    newMail.Matching.AddRange(sifted.Matching);
                    continue;
                }

                TimeSpan stood = _differences.StoodFor(
                    "as they are\0" + LookKeyOf(mailbox.Compared.Mailbox, folder), mails.Count, held.Count,
                    standing.Judgement.Windows == WindowsSearchCondition.Done, SearchCheckClock());
                if (left.Count == 0 || stood < DifferenceWatch.AnnouncementTime)
                {
                    continue;
                }

                MissingMailsResult pairs = MissingMails.Pair(mails, entries.Select(e => new IndexFolderRow(e.Subject, e.Size, null, e.ModifiedUtc, e.ItemUrl)).ToList());
                var missing = new HashSet<string>(pairs.Missing.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
                if (left.Any(m => missing.Contains(m.EntryId)))
                {
                    throw SearchRefusalTexts.Of(new SearchStanding(standing.Judgement, new[] { NotInTheIndex(mailbox, folder, pairs, mails.Count, entries.Count, stood) }));
                }

                var gone = new HashSet<string>(pairs.LeftoverEntries.Select(e => e.ItemUrl).OfType<string>(), StringComparer.OrdinalIgnoreCase);
                GoByTheIndex(
                    mails.Select(m => m.EntryId).Where(id => !missing.Contains(id)).ToList(),
                    entries.Select(e => e.ItemUrl).OfType<string>().Where(url => !gone.Contains(url)).ToList());
                settled.AsTheyWere.Add(SearchRefusalTexts.SearchedAsTheyWere(left.Count, folder.Path, mailbox.Compared.Mailbox.Name));
            }

            return settled;
        }

        private static FolderVerdict? FolderWith(MailboxStanding mailbox, string? folderEntryId)
        {
            return folderEntryId == null
                ? null
                : mailbox.Compared.Folders.FirstOrDefault(f => f.FolderEntryIds.Contains(folderEntryId, StringComparer.OrdinalIgnoreCase));
        }

        /// <summary>A mailbox that cannot answer because the index has nothing of a mail that waits to be sent, or of a draft.</summary>
        private static MailboxStanding NotInTheIndex(
            MailboxStanding mailbox, FolderVerdict folder, MissingMailsResult pairs, int inOutlook, int inIndex, TimeSpan stood)
        {
            return new MailboxStanding(
                mailbox.Compared, SearchVerdict.UnreadableMails, folder,
                new MissingMailsView
                {
                    Folder = folder.Path, Store = mailbox.Compared.Mailbox.Name, InOutlook = inOutlook, InIndex = inIndex,
                    Missing = pairs.Missing.Select(DescribeMissing).ToList(),
                },
                SearchRemedies.For(SearchVerdict.UnreadableMails, null, WindowsSearchCondition.Done, mailToSend: true))
            {
                MailsMissing = pairs.Missing.Count,
                FolderMissing = pairs.Missing.Count,
                FolderStood = stood,
                FoldersNotComplete = folder.FolderEntryIds,
            };
        }

        /// <summary>
        /// Refuses for new mail that was not read whole and does not match as far as it was read, unless the index has searched
        /// it: it holds every mail of the folder, or for a folder read whole this very mail.
        /// </summary>
        private void RefuseWhatIsInDoubt(NewMailCheck? newMail, HashSet<string> heldWhole, FoldersReadWhole readWhole, LeftOutHere leftOut)
        {
            bool Searched(ComMailBrief mail) => OutlookComSession.IsReadWhole(mail.FolderKind)
                ? readWhole.Held.Contains(mail.EntryId)
                : mail.FolderEntryId != null && heldWhole.Contains(mail.FolderEntryId);
            IGrouping<string, ComMailBrief>? folder = newMail?.Doubtful
                .Where(m => !leftOut.IsOut(m.StoreId) && !Searched(m))
                .GroupBy(m => m.FolderEntryId ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();
            if (folder != null)
            {
                ComMailBrief first = folder.First();
                throw SearchRefusalTexts.NewMailNotRead(
                    first.StoreDisplayName, StoreIdForEntries(first.StoreId, null), first.FolderPath ?? first.FolderName,
                    OutlookIds.FolderIdFromEntryId(first.FolderEntryId), folder.Count());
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
        /// A mailbox that did not open went by its place. Where another stands there now that opens, it is searched like any other,
        /// so that its mark says nothing any more: the answer says that it is back, unless it is left out by its own id by now.
        /// </summary>
        private void TakeInWhatOpensAgain(LeftOutHere here, IReadOnlyList<LeftOutMailbox> marks, IReadOnlyList<ComStoreDetail> open, string? onlyStore)
        {
            foreach (LeftOutMailbox mark in marks.Where(m => UnopenedMailbox.PlaceOf(m.StoreEntryId) != null))
            {
                int place = UnopenedMailbox.PlaceOf(mark.StoreEntryId)!.Value;
                ComStoreDetail? there = open.FirstOrDefault(s => s.ProfilePosition == place && s.OpenFailure == null);
                if (there != null && marks.Of(there.StoreId) != null)
                {
                    LeftOut.TakeBack(mark.StoreEntryId);
                }
                else if (there != null && (onlyStore == null || string.Equals(there.StoreId, onlyStore, StringComparison.OrdinalIgnoreCase)))
                {
                    here.Back.Add(new LeftOutMailbox
                    {
                        StoreEntryId = mark.StoreEntryId, Name = there.DisplayName, Reason = mark.Reason, SinceUtc = mark.SinceUtc, UserDirection = mark.UserDirection,
                    });
                }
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

            IReadOnlyList<ComStoreDetail> open = WithUnopenedByPlace(OrRefuse("Outlook's list of mailboxes", () => AskOutlook(GetStoreListing, null)));
            if (scope.StoreEntryId == null && scope.FolderEntryId != null)
            {
                scope.StoreEntryId = OrRefuse("Outlook's mailbox of the folder", () => StoreEntryIdOfFolder(scope.FolderEntryId, null, open));
            }

            TakeInWhatOpensAgain(here, marks, open, scope.StoreEntryId);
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
                Only = covered.Select(m => m.Mark.StoreEntryId).ToList(), ObstaclesFirst = true, Looks = MailByMail.ForASearch,
            };
            SearchStanding standing = Settle(JudgeSearch(theirs, SearchIndexTimeoutSeconds, null, null), theirs);
            foreach ((LeftOutMailbox mark, ComStoreDetail? store) in covered)
            {
                here.Add(mark, store!, standing.Mailboxes.Any(m =>
                    m.CanAnswer && string.Equals(m.Compared.Mailbox.StoreEntryId, mark.StoreEntryId, StringComparison.OrdinalIgnoreCase)));
            }

            return here;
        }
    }
}
