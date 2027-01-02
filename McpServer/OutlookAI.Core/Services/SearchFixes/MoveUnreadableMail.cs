// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// Moves the mails of one folder that Windows Search cannot read to <see cref="NotSearchableFolder"/> of the same mailbox,
    /// where they make no search refuse. It takes no list of mails: it looks them up itself at every call, so that nothing else can be
    /// moved with it. An item of any class, because a bounce or a receipt the index lacks keeps the search refused as a mail does.
    /// Nothing from the Outbox or Drafts, because a mail moved out of the Outbox is never sent.
    /// </summary>
    internal sealed class MoveUnreadableMail : ISearchFix
    {
        private const string Aside = "'" + NotSearchableFolder.Name + "'";

        /// <summary>move_mail moves mails and nothing else.</summary>
        private const string ByHand = " A bounce, a receipt, a meeting request and what came from Deleted Items go back by hand: the user drags them in Outlook.";

        private readonly MailService _mail;

        internal MoveUnreadableMail(MailService mail)
        {
            _mail = mail;
        }

        public string Name => SearchFixNames.MoveUnreadableMail;

        public SearchFixPlan Plan(SearchFixRequest request)
        {
            ComFolderDetail folder = _mail.FolderToRepair(request.FolderId);
            string path = FolderScopeResolver.JoinNames(folder.PathSegments);
            string where = SearchRefusalTexts.Quote(path) + " of " + SearchRefusalTexts.Quote(folder.StoreDisplayName);
            if (NotSearchableFolder.Holds(path))
            {
                throw new SearchFixRefusedException(
                    "alreadyNotSearchable",
                    "Nothing was changed: " + where + " is the folder these mails are moved to, or stands in it, and a mail that the index lacks there makes no search refuse.");
            }

            IReadOnlyList<MissingMailView> mails = UnreadableIn(folder, where, request.FolderId!, out int behindTheRefusal);
            string? warning = SearchRefusalTexts.WarningOf(behindTheRefusal);
            return new SearchFixPlan
            {
                Target = OutlookIds.FolderIdFromEntryId(folder.EntryId) ?? folder.EntryId,
                State = string.Join(",", mails.Select(m => m.EntryId.ToUpperInvariant()).OrderBy(id => id, StringComparer.Ordinal)),
                Mails = mails,
                AlwaysAsks = warning != null,
                WhatHappens = SearchRefusalTexts.Join(
                    SearchRefusalTexts.Count(mails.Count, "mail") + " in " + where + " that Windows Search cannot read would be moved to the folder " + Aside
                        + " at the top of the same mailbox, which is made when it is not there: " + SearchRefusalTexts.Named(mails) + ".",
                    "What Windows Search does not read there makes no search refuse, and an answer says how many mails that are. Nothing is deleted, and move_mail puts "
                        + (mails.Count == 1 ? "it" : "each of them") + " back." + ByHand,
                    warning),
            };
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            ComFolderDetail folder = _mail.FolderToRepair(request.FolderId);
            string where = SearchRefusalTexts.Quote(FolderScopeResolver.JoinNames(folder.PathSegments)) + " of " + SearchRefusalTexts.Quote(folder.StoreDisplayName);
            RefuseMailToSend(folder, where);
            string target;
            bool made;
            try
            {
                target = _mail.NotSearchableFolderBeside(folder, out made);
            }
            catch (OperationOutcomeException ex) when (ex.Outcome == MutationOutcome.Unchanged)
            {
                throw NotDone(folder, "folderNotMade", "The folder " + Aside + " could not be made in " + SearchRefusalTexts.Quote(folder.StoreDisplayName) + ". " + ex.Message);
            }

            IReadOnlyList<MissingMailView> mails = plan.Mails ?? Array.Empty<MissingMailView>();
            List<SearchFixMovedMail> results = Move(mails, plan.Target, target, out bool unsure);
            int moved = results.Count(r => r.HasMoved);
            string madeNow = made ? ", which was made for " + (moved == 1 ? "it" : "them") : string.Empty;
            if (moved == 0 && !unsure)
            {
                string failed = "No mail could be moved out of " + where + ". " + results[0].Error;
                string byHand = SearchRefusalTexts.MoveByHand(mails.Count);
                if (!made)
                {
                    throw NotDone(folder, "nothingMoved", failed + " " + byHand);
                }

                // A refusal says that nothing was changed, and a new folder is a change.
                return new SearchFixOutcome
                {
                    Fix = Name,
                    Status = "partly_done",
                    Message = failed + " The folder " + Aside + " was made at the top of the same mailbox, and is empty.",
                    Moved = results,
                    Advice = new[] { byHand + " Or search again: the refusal names the call that leaves the mailbox out of searches." },
                };
            }

            bool all = results.All(r => r.Error == null);
            return new SearchFixOutcome
            {
                Fix = Name,
                Status = all ? "done" : "partly_done",
                Message = (all ? string.Empty : moved.ToString("N0", CultureInfo.InvariantCulture) + " of ") + SearchRefusalTexts.Count(mails.Count, "mail")
                    + (moved == 1 ? " was" : " were") + " moved from " + where + " to the folder " + Aside + " at the top of the same mailbox" + madeNow
                    + ". What Windows Search does not read there makes no search refuse, and an answer says how many mails that are."
                    + (all ? string.Empty : " In 'moved', 'error' says what went wrong with a mail, or what is not known of it.")
                    + " Search again: whether it answers now shows there.",
                Moved = results,
                Advice = moved == 0 ? null : new[]
                {
                    "To put a mail back: move_mail with ids = its id in 'moved' and folder_id = its fromFolderId. The id it had before the move is no longer valid." + ByHand,
                },
            };
        }

        /// <summary>
        /// The mails the index lacks, of this one folder. Twice, from both sides: the look says that Windows Search has had its
        /// time for them, and the list made now says that they still stand there and are still missing. A mail that came in
        /// between the two is in only one of them. <paramref name="behindTheRefusal"/> counts them over every folder the index files
        /// as this one, as the refusal did: what so many mean does not change with the folder they stand in.
        /// </summary>
        private IReadOnlyList<MissingMailView> UnreadableIn(ComFolderDetail folder, string where, string folderId, out int behindTheRefusal)
        {
            SearchStanding standing = _mail.LookAt(new SearchCheckScope
            {
                StoreEntryId = folder.StoreEntryId,
                FolderEntryId = folder.EntryId,
                IncludeSubfolders = false,
                Looks = MailByMail.Whole,
            });
            MailboxStanding? mailbox = standing.Mailboxes.FirstOrDefault();
            if (mailbox?.Verdict == SearchVerdict.UnreadableMails)
            {
                RefuseMailToSend(folder, where);
            }

            string? own = OutlookIds.FolderIdFromEntryId(folder.EntryId);
            bool StandsElsewhere(MissingMailView mail) => mail.FolderId != null && mail.FolderId != own && mail.FolderId != folderId;
            if (mailbox?.Remedy?.Fix != Name)
            {
                MissingMailView? elsewhere = standing.Judgement.Failure == null && mailbox != null && mailbox.CanAnswer && mailbox.Compared.Mailbox.IndexStore != null
                    ? _mail.FindMissingMails(folderId).Missing.FirstOrDefault(StandsElsewhere)
                    : null;
                throw elsewhere != null ? OtherFolder(where, elsewhere.FolderId!) : SearchFixTexts.DoesNotFit(standing, where);
            }

            var known = new HashSet<string>(mailbox.Missing!.Missing.Select(m => m.EntryId), StringComparer.OrdinalIgnoreCase);
            behindTheRefusal = known.Count;
            ILookup<bool, MissingMailView> missing = _mail.FindMissingMails(folderId).Missing.Where(m => known.Contains(m.EntryId)).ToLookup(StandsElsewhere);
            if (missing[false].Any())
            {
                return missing[false].ToList();
            }

            throw missing[true].Any()
                ? OtherFolder(where, missing[true].First().FolderId!)
                : new SearchFixRefusedException(
                    SearchFixTexts.NothingToRepair, "Nothing was changed: the mails that were missing from " + where + " are in the index now, or gone. Search again.");
        }

        /// <summary>The index files several folders of one name as one, and the mail stands in another of them than this repair was asked for.</summary>
        private SearchFixRefusedException OtherFolder(string where, string folderId)
        {
            ComFolderDetail other = _mail.FolderToRepair(folderId);
            SearchFixOffer? instead = other.HoldsMailToSend == false ? new SearchFixOffer(Name, folderId: folderId) : null;
            return new SearchFixRefusedException(
                "otherFolder",
                SearchRefusalTexts.Join(
                    "Nothing was changed: the index holds every mail of " + where + ". What it lacks stands in "
                        + SearchRefusalTexts.Quote(FolderScopeResolver.JoinNames(other.PathSegments)) + ", which the index files as the same folder, because it has the same name.",
                    instead == null ? null : SearchFixTexts.AskFirst),
                instead);
        }

        private void RefuseMailToSend(ComFolderDetail folder, string where)
        {
            if (folder.HoldsMailToSend == false)
            {
                return;
            }

            throw NotDone(
                folder,
                "mailToSend",
                (folder.HoldsMailToSend == true
                    ? where + " holds mail that is still to be sent"
                    : "Outlook did not say where Drafts and the Outbox of " + SearchRefusalTexts.Quote(folder.StoreDisplayName) + " are, or did not give every folder above "
                        + SearchRefusalTexts.Quote(FolderScopeResolver.JoinNames(folder.PathSegments)) + ", so mail that is still to be sent could stand there")
                + ", and no repair moves that: a mail moved out of the Outbox is never sent. In Outlook the user can send it or delete it.");
        }

        /// <summary>One at a time, so that what is known of each mail does not depend on the next one.</summary>
        private List<SearchFixMovedMail> Move(IReadOnlyList<MissingMailView> mails, string fromFolderId, string targetFolderId, out bool unsure)
        {
            List<SearchFixMovedMail> results = new List<SearchFixMovedMail>(mails.Count);
            unsure = false;
            string? stopped = null;
            foreach (MissingMailView mail in mails)
            {
                SearchFixMovedMail result = new SearchFixMovedMail { Id = mail.EntryId, Subject = mail.Subject, FromFolderId = fromFolderId };
                results.Add(result);
                if (stopped != null)
                {
                    result.Error = "Not tried, because an earlier one stopped the repair: " + stopped;
                    continue;
                }

                MoveItemView item;
                try
                {
                    item = _mail.MoveItems(new[] { mail.EntryId }, targetFolderId, anyClass: true).Items[0];
                }
                catch (Exception ex) when (ex is not OutOfMemoryException && !(ex is OperationCanceledException && results.Count == 1))
                {
                    result.Error = stopped = ex.Message;
                    unsure |= !(ex is OperationOutcomeException known && known.Outcome == MutationOutcome.Unchanged);
                    continue;
                }

                if (item.HasMoved)
                {
                    result.HasMoved = true;
                    result.Id = item.NewEntryId;
                    result.FromFolderId = item.FromFolderId ?? fromFolderId;
                }

                result.Error = item.Error;
                if (!item.Ok && item.Outcome != MutationOutcome.Unchanged)
                {
                    // Outlook did not answer, or the move could not be written to the audit log: the next one would go the same way.
                    stopped = item.Error;
                    unsure |= !item.HasMoved;
                }
            }

            return results;
        }

        private SearchFixRefusedException NotDone(ComFolderDetail folder, string reason, string message)
        {
            SearchFixOffer? instead = SearchFixTexts.LeavingOutInstead(_mail.StoreIdOfFolder(folder));
            return new SearchFixRefusedException(
                reason, SearchRefusalTexts.Join("Nothing was moved.", message, instead == null ? null : SearchFixTexts.AskFirst), instead);
        }
    }
}
