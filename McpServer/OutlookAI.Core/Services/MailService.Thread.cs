// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    // thread: a whole conversation, or a refusal. It goes the way of a search (MailService.SearchFrame.cs), with one
    // thing more: Outlook's own conversation of the mail passed as id, which reaches the mailbox that mail stands in
    // and answers for it where the index cannot.
    public sealed partial class MailService
    {
        /// <summary>
        /// Time budget for Outlook's own conversation: the new-mail check's, because it is the same kind of work, and so
        /// the same class of operation (<c>ComOperationClasses</c>), against which a budget is judged. It carries the
        /// connect floor too: this may be the call that starts Outlook.
        /// </summary>
        public const int ThreadWalkBudgetMs = SweepBudgetMs;

        private const string WaitsToBeSentText =
            "This mail waits in the Outbox, and a program that opens it there can stop it from being sent. Pass its conversation_id, or the id of "
            + "another mail of the conversation.";

        /// <summary>The prefixes of a reply or a forward before a subject, in any language: what is left is the conversation's topic.</summary>
        private static readonly Regex ReplyPrefixes = new Regex(@"^\s*(\p{L}{1,5}(\[\d+\])?\s?:\s*)+", RegexOptions.CultureInvariant);

        /// <summary>
        /// Resolves a conversation by its id, by one of its mails, or both. <paramref name="storeId"/> has the index asked
        /// about that mailbox alone. <paramref name="heldBackCode"/> is the code of the answer that held this call back once.
        /// </summary>
        /// <exception cref="SearchRefusedException">A member could be missing: the index is not complete for a mailbox, and Outlook did not make up for it.</exception>
        public ThreadOutcome Thread(string? conversationId, string? id, string? storeId, int top = ThreadTopDefault, string? heldBackCode = null)
        {
            top = Math.Clamp(top, 1, ThreadTopCap);
            conversationId = string.IsNullOrWhiteSpace(conversationId) ? null : conversationId!.Trim();
            if (conversationId == null && id == null)
            {
                throw new ArgumentException("Provide conversation_id (from a hit) or id (a hit id / EntryID).");
            }

            Stopwatch stopwatch = Stopwatch.StartNew();
            using HeldBackOnce.Attempt attempt = _heldBack.Begin(heldBackCode, RequestToken());
            ThreadOutcome answer = WaitingForWhatComes(() => ThreadNow(conversationId, id, storeId, top, attempt));
            answer.ElapsedMs = stopwatch.ElapsedMilliseconds;
            return answer;
        }

        private ThreadOutcome ThreadNow(string? conversationId, string? id, string? storeId, int top, HeldBackOnce.Attempt attempt)
        {
            CachedHit? referenced = null;
            bool waits = id != null && _hits.TryGetValue(id, out referenced) && referenced.WaitsToBeSent;
            string? conversationAskedFor = conversationId;
            conversationId ??= referenced?.ConversationId;
            if (waits && conversationId == null)
            {
                throw new ArgumentException(WaitsToBeSentText, nameof(id));
            }

            SearchRequest request = new SearchRequest { StoreId = storeId, Top = top, Attempt = attempt };
            SearchGround ground = FindGround(request);

            // Outlook before the index: what comes in after it is in the index's answer, or in the check of new mail.
            ThreadLiveInfo live = new ThreadLiveInfo { Error = waits ? "WaitsInTheOutbox" : "NoAnchorItem" };
            ComConversation? walk = null;
            string? askedFor = null;
            Exception? walkFailure = null;
            if (id != null && !waits)
            {
                try
                {
                    walk = ReadConversationInOutlook(id, top, live, out askedFor);
                }
                catch (Exception ex) when (conversationId != null && ex is not OutOfMemoryException)
                {
                    walkFailure = ex;
                    live.Error = ex.Message.StartsWith(WaitsToBeSentText, StringComparison.Ordinal) ? "WaitsInTheOutbox" : DescribeWalkFailure(ex);
                }
            }

            request.HeldBackAs = SameThread(conversationAskedFor, askedFor ?? referenced?.LocatedEntryId ?? id, storeId);
            conversationId ??= walk?.ConversationId;

            // Without an ID nothing is looked for, not in the Outbox either: that Outlook did not give that folder would be untrue.
            ProvenSearch proven = new ProvenSearch { WaitingNotRead = 0 };
            if (conversationId != null)
            {
                try
                {
                    proven = ProveConversation(request, ground, conversationId, walk, top);
                }
                catch (SearchRefusedException refused) when (WayOn(refused.Refusal, id != null, storeId, walk) is string wayOn)
                {
                    throw new SearchRefusedException(refused.Refusal, refused.Message + " " + wayOn);
                }
            }

            IReadOnlyList<IndexHit> indexed = proven.Index.Hits;

            // What a search leaves out is no member either, but for the very mail that was asked about.
            List<ComMailBrief> walked = (walk?.Members ?? Array.Empty<ComMailBrief>())
                .Where(m => m.FolderEntryId == null || !proven.SyncIssues.Contains(m.FolderEntryId) || string.Equals(m.EntryId, askedFor, StringComparison.OrdinalIgnoreCase))
                .ToList();
            IReadOnlyList<ComMailBrief> cameIn = proven.NewMail;
            if (walkFailure != null && indexed.Count + cameIn.Count == 0)
            {
                // Nothing is known of this conversation: why the mail that was named does not open says more.
                ExceptionDispatchInfo.Capture(walkFailure).Throw();
            }

            string? notOnThisPc = GoThrough(request, proven);

            IReadOnlyList<ComMailBrief> added = FreshMerge.SelectFreshOnly(walked.Concat(cameIn).ToList(), indexed, out _, proven.ReadFromOutlook);
            live.MembersAdded = added.Count(walked.Contains);

            // proven.AsTheyWere is not passed on: an edit gives a mail new words and no other conversation. The newest survive
            // the cap, and the answer reads oldest first.
            List<HitSummary> hits = Newest(indexed, added, top, SnippetCharsDefault, item => walked.Contains(item) ? "com" : "live")
                .Reverse()
                .Select(register => register())
                .ToList();

            string? onlyStore = storeId == null ? null : request.ScopeStoreName;
            List<string> advice = new List<string>(proven.CameBack.Select(SearchRefusalTexts.BackInSearches));
            advice.AddRange(proven.StandingApart);
            bool another = walk != null && !string.Equals(walk.StoreEntryId, request.ScopeStoreEntryId, StringComparison.OrdinalIgnoreCase);
            advice.AddRange(DescribeThreadScope(conversationId == null, onlyStore, storeId, another ? walk : null));
            advice.AddRange(SearchRefusalTexts.OfWaitingMailInAConversation(
                proven.WaitingInDoubt.Select(m => m.CreatedTime).ToList(), proven.WaitingNotRead, cameIn.Any(WaitsToBeSent)));

            return new ThreadOutcome
            {
                NotOnThisPc = notOnThisPc,
                ConversationId = conversationId,
                Source = indexed.Count > 0 ? "index" : walk != null ? "com" : cameIn.Count > 0 ? "live" : "index",
                Hits = hits,
                Truncated = indexed.Count + added.Count > top || walk?.More == true,
                ScopeStore = onlyStore,
                NotSearched = proven.NotSearched,
                Live = live,
                Advice = advice.Count == 0 ? null : advice,
            };
        }

        /// <summary>
        /// The members the index holds and those among the new mail, once it is shown that no mailbox can hold another. A mail
        /// whose conversation ID Outlook did not give is in doubt. The search's own way with doubt settles a draft, by the index
        /// or by opening it, and has the answer say how many waiting mails are in doubt.
        /// </summary>
        private ProvenSearch ProveConversation(SearchRequest request, SearchGround ground, string conversationId, ComConversation? walk, int top)
        {
            FolderScopeResolution? folderScope = ground.FolderScope;
            IndexQuery query = AskForConversation(conversationId, ground.Scope, top + 1);
            GivenByOutlook? given = walk == null ? null : new GivenByOutlook(
                walk.StoreEntryId, (mailbox, judgedBy) => WhatOutlookDidNotGive(mailbox, walk, conversationId, judgedBy));
            ProvenSearch proven = Prove(
                request, ground.IndexAddressable ? query : null, folderScope,
                leavingOut => CheckNewMail(
                    request, null, null, null, ground.Staleness, leavingOut,
                    mail => mail.ConversationId == null ? (bool?)null
                        : new[] { conversationId, walk?.ConversationId }.Contains(mail.ConversationId, StringComparer.OrdinalIgnoreCase)),
                given);
            UseOutlookStoreNames(proven.Index.Hits, proven.ByTheIndex?.Mailboxes);
            return AnotherConversation(conversationId, query, proven, walk, top) is SearchRefusedException wrong ? throw wrong : proven;
        }

        private static IndexQuery AskForConversation(string conversationId, string scope, int top)
        {
            return new IndexQuery
            {
                Scope = scope,

                // Message rows of every item class: a meeting request and its acceptances share the mail's
                // ConversationID and index as 'calendar', and they are members.
                Kinds = KindFilter.MessagesOnly,
                ConversationIdEquals = conversationId,
                Top = top,
            };
        }

        /// <summary>A subject without what a reply or a forward puts before it.</summary>
        internal static string TopicOf(string? subject)
        {
            return ReplyPrefixes.Replace(subject ?? string.Empty, string.Empty).Trim();
        }

        /// <summary>What else gives an answer while a mailbox refuses: that of the mail alone, which Outlook reads itself. Null when nothing does.</summary>
        private string? WayOn(SearchRefusal refusal, bool withMail, string? storeId, ComConversation? walk)
        {
            if (refusal.Store == null)
            {
                return null;
            }

            if (!withMail)
            {
                return "What also works: thread with the id of one of the conversation's mails and the store_id of that mail's mailbox. Outlook then reads the "
                    + "conversation there itself, and no other mailbox has to be complete.";
            }

            string? own = walk == null || storeId != null ? null : StoreIdForEntries(walk.StoreEntryId, null);
            return own == null || refusal.StoreId == own || refusal.AlsoNotComplete?.Contains(walk!.StoreDisplayName) == true
                ? null
                : "What also works: thread with this id and store_id=" + own + ", for the conversation's mails in '" + walk!.StoreDisplayName + "' alone.";
        }

        /// <summary>Outlook's own conversation of the mail <paramref name="id"/> names, and what of it goes into the answer's own account.</summary>
        private ComConversation ReadConversationInOutlook(string id, int top, ThreadLiveInfo live, out string? askedFor)
        {
            Stopwatch clock = Stopwatch.StartNew();
            askedFor = null;
            try
            {
                (string entryId, string? storeId, _, _, _) = ResolveToEntryId(id);
                askedFor = entryId;
                ComConversation walk = _gateway.Run(
                    s => s.TryGetConversationItems(entryId, storeId ?? StoreOfUid(entryId, GetStoreListing(s))?.StoreId, top, out string? error)
                        ?? throw (error == ComErrorTokens.WaitsInOutbox
                            ? new ArgumentException(WaitsToBeSentText, nameof(id))
                            : new InvalidOperationException("Outlook did not give the conversation of this mail (" + (error ?? "unknown") + ").")),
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
        /// The refusal when what the index gave for <paramref name="conversationId"/> is not the conversation Outlook has, and so
        /// says nothing of the other mailboxes; null when it is. Under the ID Outlook gives the conversation, it is another one when none of its
        /// mails has the topic of one of Outlook's, though the index holds one of Outlook's mails. Under another ID it is another one unless the
        /// two have a mail in common: two conversations can have one subject.
        /// </summary>
        private SearchRefusedException? AnotherConversation(
            string conversationId, IndexQuery query, ProvenSearch proven, ComConversation? walk, int top)
        {
            if (walk == null)
            {
                return null;
            }

            bool sameId = string.Equals(conversationId, walk.ConversationId, StringComparison.OrdinalIgnoreCase);
            HashSet<string> topics = new HashSet<string>(walk.Members.Select(m => TopicOf(m.Subject)), StringComparer.OrdinalIgnoreCase);
            bool IsThisOne(IndexSearchResult found) =>
                found.Hits.Any(r => sameId ? topics.Contains(TopicOf(r.Subject)) : walk.Members.Any(m => FreshMerge.IsDuplicate(m, r)));
            if (IsThisOne(proven.Index))
            {
                return null;
            }

            // The index can have taken a mail in right after it was searched, so it is searched once more before it is held against it.
            if (sameId
                && (proven.Index.Hits.Count > top
                    || !TheIndexHoldsOneOf(walk, proven.ByTheIndex)
                    || IsThisOne(OrRefuse("the index's answer to the search", () => _index.Search(query, SearchIndexTimeoutSeconds)))))
            {
                return null;
            }

            return new SearchRefusedException(
                new SearchRefusal { Reason = "notChecked", Store = walk.StoreDisplayName, StoreId = StoreIdForEntries(walk.StoreEntryId, null) },
                SearchRefusalTexts.Opening + (sameId
                    ? "the index holds mail of this conversation in '" + walk.StoreDisplayName + "', and not under the ID Outlook gives it, so it cannot be asked for the other mails."
                    : "the mails the index has under conversation_id are not those of the mail passed as id. Call thread with id alone."));
        }

        /// <summary>
        /// Whether the index holds one of Outlook's members in a folder it answered for. They are looked up one by one, because equal
        /// numbers do not say it of a mail that has just come in: another can have gone.
        /// </summary>
        private bool TheIndexHoldsOneOf(ComConversation walk, SearchStanding? answered)
        {
            if (answered == null)
            {
                return false;
            }

            NewMailCheck members = new NewMailCheck(new SweepInfo());
            members.Seen.AddRange(walk.Members.Where(
                m => OutlookComSession.IsMailItemClass(m.MessageClass) && answered.Mailboxes.Any(b => FolderWith(b, m.FolderEntryId)?.ReadWhole == false)));
            members.Doubtful.AddRange(members.Seen);
            return AlsoInTheIndex(members, answered).Count > 0;
        }

        /// <summary>
        /// What stays the index's to answer of the mailbox the conversation was read in: the folders Outlook leaves out of one,
        /// or the whole mailbox when Outlook did not give all of it.
        /// </summary>
        private IReadOnlyList<MailboxStanding> WhatOutlookDidNotGive(
            MailboxStanding mailbox, ComConversation walk, string conversationId, SearchCheckScope judgedBy)
        {
            if (!OutlookGaveAllOf(mailbox, walk, conversationId))
            {
                return new[] { mailbox };
            }

            List<MailboxStanding> left = new List<MailboxStanding>();
            foreach (ComDefaultFolderInfo folder in walk.FoldersApart)
            {
                SearchCheckScope scope = new SearchCheckScope
                {
                    StoreEntryId = walk.StoreEntryId, FolderEntryId = folder.EntryId, NewMail = judgedBy.NewMail, Looks = judgedBy.Looks,
                };
                SearchStanding standing = Settle(JudgeSearch(scope), scope);
                left.AddRange(standing.Judgement.Failure == null ? standing.Mailboxes : throw SearchRefusalTexts.Of(standing));
            }

            return left;
        }

        /// <summary>
        /// Whether Outlook's own conversation is all of it in this mailbox, <see cref="ComConversation.FoldersApart"/> aside. What
        /// keeps a mailbox from being whole on this PC, such as a period of mail that is not downloaded, is no matter here: those
        /// folders are judged with the same obstacle and refuse by it.
        /// </summary>
        private bool OutlookGaveAllOf(MailboxStanding standing, ComConversation walk, string conversationId)
        {
            // Of a shared mailbox the index holds nothing of, Outlook does not say whether it keeps all of it here.
            MailboxToJudge mailbox = standing.Compared.Mailbox;
            if (walk.NotWhole != null || mailbox.Obstacles.Contains(MailboxObstacle.SharedNotInTheIndex))
            {
                return false;
            }

            if (mailbox.IndexStore == null)
            {
                return true;
            }

            // A member the index holds and Outlook lacks shows that Outlook's conversation is not all there is, also where the check of new
            // mail has read it: another can lack in a folder that check does not look in.
            IndexSearchResult held = OrRefuse(
                "the index's answer to the search",
                () => _index.Search(AskForConversation(conversationId, mailbox.IndexStore.StorePrefix, WsSqlBuilder.MaxTop), SearchIndexTimeoutSeconds));
            UseOutlookStoreNames(held.Hits, new[] { standing });
            DateTime? oldest = walk.More ? walk.Members.Min(m => m.ReceivedTime) : null;
            return !held.CandidatesExhausted && held.Hits
                .Where(r => SearchedPlaces.StandsIn(mailbox, r) && !mailbox.LeavesOut(FolderScopeResolver.JoinNames(r.FolderSegments))
                    && !standing.LeftoverUrls.Contains(r.ItemUrl))
                .All(r => r.DateReceivedUtc <= oldest
                    || walk.FoldersApart.Any(f => string.Equals(f.Name, r.FolderSegments.ElementAtOrDefault(mailbox.FiledAs == null ? 0 : 1), StringComparison.OrdinalIgnoreCase))
                    || walk.Members.Any(m => FreshMerge.IsDuplicate(m, r)));
        }

        /// <summary>
        /// One content-free word for why Outlook gave no conversation: never a subject, never a body. An Outlook that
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
        /// Which mailboxes the answer is about, where that is not simply all of them. None of these is a gap: a mailbox
        /// the caller chose is all that was asked for.
        /// </summary>
        private IEnumerable<string> DescribeThreadScope(bool withoutConversationId, string? onlyStore, string? storeId, ComConversation? inAnother)
        {
            if (withoutConversationId)
            {
                yield return "Outlook gives this mail no conversation ID, so it stands alone here. Whether other mails belong to it cannot be told.";
            }

            if (onlyStore != null)
            {
                // Two mailboxes can have one name.
                bool alike = string.Equals(inAnother?.StoreDisplayName, onlyStore, StringComparison.OrdinalIgnoreCase);
                string Named(string store, string? id) => "'" + store + "'" + (alike ? " (store_id " + id + ")" : string.Empty);
                yield return "Only " + Named(onlyStore, storeId) + " was read"
                    + (string.IsNullOrEmpty(inAnother?.StoreDisplayName)
                        ? string.Empty
                        : ", and what Outlook itself has of this conversation in " + Named(inAnother!.StoreDisplayName!, StoreIdForEntries(inAnother.StoreEntryId, null)))
                    + ". Call thread without store_id for its mails in every mailbox.";
            }
        }
    }
}
