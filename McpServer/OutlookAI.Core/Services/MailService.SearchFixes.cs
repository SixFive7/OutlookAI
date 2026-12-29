using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services.SearchFixes;

namespace OutlookAI.Core.Services
{
    // fix_search (question 260): the repairs a refused search names. This is the frame around them: it asks for the user's
    // yes the way send does and writes the audit log. What a repair looks at and changes is in Services/SearchFixes.
    public sealed partial class MailService
    {
        /// <summary>The audit line written before a repair starts, with what approved it.</summary>
        internal const string FixStartedOperation = "fix_search_started";

        /// <summary>The audit line of what a repair came to.</summary>
        internal const string FixOperation = SearchFixNames.Tool;

        /// <summary>The audit line of a repair that was approved and refused: nothing was changed.</summary>
        internal const string FixRefusedOperation = "fix_search_refused";

        /// <summary>What a preview tells the model, after what would happen.</summary>
        internal const string FixPreviewAdvice =
            "Unless the user has already told you to repair without asking, tell them what would happen, ask whether to do it, "
            + "and wait for the answer. After their yes call fix_search again with the same arguments and this confirm_token. "
            + "It has no time limit and fits for as long as things are as they are now.";

        /// <summary>The same for a repair of more mails than a refusal names: words given up front cover mails the user was told of one by one.</summary>
        internal const string FixAlwaysAsksAdvice =
            "Tell the user what would happen, with the number of mails and the warning, ask whether to do it, and wait for the "
            + "answer, also when they told you before to repair without asking: that covers only mails they were told of one by "
            + "one. After their yes call fix_search again with the same arguments and this confirm_token. It has no time limit and "
            + "fits for as long as things are as they are now.";

        /// <summary>What a token given for this repair, before things changed, is answered with.</summary>
        internal const string FixStateChangedMessage =
            "What this repair would do has changed since this confirm_token was given, so it no longer fits. Nothing was changed. "
            + "Call fix_search with the same arguments and without confirm_token: that shows what would happen now, with a new "
            + "confirm_token.";

        /// <summary>What a token that was not given for this repair is answered with.</summary>
        internal const string WrongFixCodeMessage =
            "This confirm_token was not given for this repair. Nothing was changed. Call fix_search with the same arguments and "
            + "without confirm_token: that shows what would happen, with the confirm_token that fits it.";

        private readonly object _fixGate = new object();

        /// <summary>How often each repair was done in this process, by what it is about: a yes that was carried out is used up, also where nothing else tells.</summary>
        private readonly ConcurrentDictionary<string, int> _fixesDone = new ConcurrentDictionary<string, int>(StringComparer.Ordinal);
        private IReadOnlyList<ISearchFix>? _searchFixes;

        /// <summary>
        /// The repairs, which a test replaces. Made at the first repair and not with the service: whatever only reads must be
        /// able to see that it cannot reach one.
        /// </summary>
        internal IReadOnlyList<ISearchFix> SearchFixes
        {
            get => _searchFixes ??= new ISearchFix[]
            {
                new MoveUnreadableMail(this),
                new RestartWindowsSearch(this, new WindowsSearchService()),
                new KeepAllMail(this, profile => new LiveProfileSectionRegistry(profile)),
                new LeaveMailboxOut(this),
            };
            set => _searchFixes = value;
        }

        /// <summary>
        /// Carries out one repair of the search, or says what it would do. Two ways, exactly <see cref="Send"/>'s:
        /// <list type="number">
        /// <item>Without a confirm code and without the user's words nothing is changed: the answer says what would happen,
        /// with the code that carries it out. The repair looks for itself at every call, and the code fits only that repair, of
        /// that mailbox or folder, in the state it was in.</item>
        /// <item>With the user's own words, telling the AI to repair without asking, one call carries it out and the words go
        /// into the audit log. They decide: a code beside them that does not fit is set aside, and the audit log says so.</item>
        /// </list>
        /// A repair that only takes an earlier one back needs neither, and one that reaches further than such words can have meant
        /// (<see cref="SearchFixPlan.AlwaysAsks"/>) goes by the code alone. Refusals throw <see cref="SearchFixRefusedException"/>, one for something that
        /// comes by itself only after it was waited for as a search does.
        /// </summary>
        public SearchFixOutcome FixSearch(SearchFixRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            ISearchFix fix = FixNamed(request);
            string? code = string.IsNullOrWhiteSpace(request.ConfirmToken) ? null : request.ConfirmToken!.Trim();
            string? direction = UserApproval.NormaliseUserDirection(request.UserDirection);
            bool showing = code == null && direction == null;
            try
            {
                SearchFixPlan plan = WaitingForWhatComes(() => fix.Plan(request));
                showing = plan.NeedsYes && code == null && (direction == null || plan.AlwaysAsks);
                return showing ? Preview(fix, plan) : CarryOut(fix, request, Approve(fix, plan, code, direction));
            }
            catch (SearchFixRefusedException ex) when (!showing)
            {
                AuditFixRefused(fix, request, ex.Reason, direction);
                throw;
            }
        }

        private ISearchFix FixNamed(SearchFixRequest request)
        {
            string name = (request.Fix ?? string.Empty).Trim();
            ISearchFix? fix = SearchFixes.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));
            if (fix == null)
            {
                throw new ArgumentException(
                    (name.Length == 0 ? "fix is required" : "'" + name + "' is no repair of this tool")
                    + ": it is one of " + string.Join(", ", SearchFixes.Select(f => f.Name))
                    + ". A refused search names the one that fits, with its arguments.",
                    "fix");
            }

            // Taken for a repair, it would do the very thing the call wants undone.
            if (request.Undo && !string.Equals(fix.Name, SearchFixNames.LeaveMailboxOut, StringComparison.Ordinal))
            {
                throw new ArgumentException(
                    "undo belongs to " + SearchFixNames.LeaveMailboxOut + " only. Nothing was changed. Mails moved by "
                    + SearchFixNames.MoveUnreadableMail + " are put back with move_mail.",
                    "undo");
            }

            return fix;
        }

        private SearchFixOutcome Preview(ISearchFix fix, SearchFixPlan plan)
        {
            return new SearchFixOutcome
            {
                Fix = fix.Name,
                Status = "needs_yes",
                Message = "Nothing was changed yet. " + plan.WhatHappens,
                ConfirmToken = UserApproval.CodeFor(ThingOf(fix, plan), StateOf(fix, plan)),
                Mails = plan.Mails?.Take(SearchRefusalTexts.MailsNamed).ToList(),
                MailsInAll = plan.Mails?.Count,
                Advice = new[] { plan.AlwaysAsks ? FixAlwaysAsksAdvice : FixPreviewAdvice },
            };
        }

        private FixApproval Approve(ISearchFix fix, SearchFixPlan plan, string? code, string? direction)
        {
            if (!plan.NeedsYes)
            {
                return new FixApproval(plan, "not_needed", direction, null);
            }

            UserApproval.Answer answer = UserApproval.Decide(code, plan.AlwaysAsks ? null : direction, ThingOf(fix, plan), StateOf(fix, plan));
            bool changed = answer.CodeMisfit == ApprovalCodeFit.Changed;
            string? misfit = answer.CodeMisfit == null ? null : changed ? "stateChanged" : "wrongConfirmToken";
            return answer.By == null
                ? throw new SearchFixRefusedException(misfit!, changed ? FixStateChangedMessage : WrongFixCodeMessage)
                : new FixApproval(plan, answer.By, direction, misfit);
        }

        private SearchFixOutcome CarryOut(ISearchFix fix, SearchFixRequest request, FixApproval approval)
        {
            // One at a time: a second call would put a second prompt on the screen, or move what the first is moving.
            if (!Monitor.TryEnter(_fixGate))
            {
                throw new SearchFixRefusedException(
                    "fixRunning", "Another repair of the search is still running. Nothing was changed by this call. Try again when that one has answered.");
            }

            try
            {
                AuditFixStarted(fix, approval);
                SearchFixOutcome outcome;
                try
                {
                    outcome = fix.Apply(request, approval.Plan);
                }
                catch (Exception ex) when (ex is not SearchFixRefusedException)
                {
                    TryAuditFix(fix, approval, "failed", ex.Message, null);
                    throw;
                }

                _fixesDone.AddOrUpdate(ThingOf(fix, approval.Plan), 1, (_, times) => times + 1);
                outcome.UserDirection = approval.Direction;
                outcome.ConfirmTokenIgnored = approval.CodeSetAside;
                string? notRecorded = TryAuditFix(fix, approval, outcome.Status, outcome.Message, outcome.Moved);
                if (notRecorded != null)
                {
                    // Not thrown, unlike send's: the ids that put the mails back stand in this answer and nowhere else.
                    outcome.Advice = (outcome.Advice ?? Array.Empty<string>())
                        .Concat(new[] { "What this repair did could not be written to the audit log: " + notRecorded }).ToList();
                }

                return outcome;
            }
            finally
            {
                Monitor.Exit(_fixGate);
            }
        }

        private static string ThingOf(ISearchFix fix, SearchFixPlan plan) => fix.Name + "|" + plan.Target;

        /// <summary>The state the plan was made in, and which time this is.</summary>
        private string StateOf(ISearchFix fix, SearchFixPlan plan)
        {
            _fixesDone.TryGetValue(ThingOf(fix, plan), out int times);
            return plan.State + "|" + times.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>Fail closed, as before a send: no repair without the line that says who approved it.</summary>
        private static void AuditFixStarted(ISearchFix fix, FixApproval approval)
        {
            try
            {
                Audit.AuditLog.Append(FixStartedOperation, FixFields(fix, approval));
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Unchanged,
                    "The repair could not be audit-logged, so it was not started: " + ex.Message + " Nothing was changed. outlook_health "
                    + "shows the audit log's state.",
                    ex);
            }
        }

        /// <summary>The line of what it came to; why it could not be written, or null when it was.</summary>
        private static string? TryAuditFix(
            ISearchFix fix, FixApproval approval, string status, string result, IReadOnlyList<SearchFixMovedMail>? moved)
        {
            try
            {
                Audit.AuditLog.Append(
                    FixOperation,
                    FixFields(fix, approval).Concat(new (string, string?)[]
                    {
                        ("status", status),
                        ("moved", moved?.Count(m => m.Error == null).ToString(CultureInfo.InvariantCulture)),
                        ("notMoved", moved?.Count(m => m.Error != null).ToString(CultureInfo.InvariantCulture)),
                        ("result", result),
                    }).ToArray());
                return null;
            }
            catch (InvalidOperationException ex)
            {
                return ex.Message;
            }
        }

        /// <summary>
        /// A refusal of a call that had the user's yes or words. Best effort: nothing was changed, whether or not this line is
        /// written, and an unwritable audit log is reported by outlook_health.
        /// </summary>
        private static void AuditFixRefused(ISearchFix fix, SearchFixRequest request, string reason, string? direction)
        {
            try
            {
                Audit.AuditLog.Append(
                    FixRefusedOperation,
                    ("fix", fix.Name),
                    ("target", request.FolderId ?? request.StoreId),
                    ("reason", reason),
                    ("userDirection", direction));
            }
            catch (InvalidOperationException)
            {
            }
        }

        private static (string Key, string? Value)[] FixFields(ISearchFix fix, FixApproval approval)
        {
            return new (string, string?)[]
            {
                ("fix", fix.Name),
                ("target", approval.Plan.Target),
                ("approvedBy", approval.By),
                ("confirmTokenIgnored", approval.CodeSetAside),
                ("userDirection", approval.Direction),
            };
        }

        // ------------------------------------------------------------------ what a repair needs of Outlook

        /// <summary>The folder a repair is asked for, as it stands in Outlook now.</summary>
        internal ComFolderDetail FolderToRepair(string? folderId)
        {
            if (string.IsNullOrWhiteSpace(folderId))
            {
                throw new ArgumentException(
                    "folder_id is required for this repair: the ID of the folder a refused search names (refused.folderId).", "folder_id");
            }

            return DescribeFolderOrThrow(folderId!, DecodeFolderIdOrThrow(folderId, "folder_id"), "folder_id");
        }

        /// <summary>The mailbox a repair is asked for, as Outlook lists it now.</summary>
        internal ComStoreDetail MailboxToRepair(string? storeId)
        {
            return string.IsNullOrWhiteSpace(storeId)
                ? throw new ArgumentException(
                    "store_id is required for this repair: the ID of the mailbox a refused search names (refused.storeId).", "store_id")
                : ResolveStoreId(storeId!, "store_id");
        }

        /// <summary>The account whose mail lands in this mailbox; null for one that is no account's own, as a shared mailbox is.</summary>
        internal ComAccountConnection? AccountOf(ComStoreDetail store) => _gateway.Run(s => s.ReadConnectionModes()).AccountOf(store.StoreId);

        /// <summary>The ID of the mailbox a folder stands in.</summary>
        internal string? StoreIdOfFolder(ComFolderDetail folder) => StoreIdForEntries(folder.StoreEntryId, folder.EntryId);

        /// <summary>
        /// The ID of <see cref="NotSearchableFolder"/> at the top of the mailbox <paramref name="folder"/> stands in, made when
        /// it is not there. Outlook compares the name itself, so one written in other letters is that folder too.
        /// </summary>
        internal string NotSearchableFolderBeside(ComFolderDetail folder, out bool made)
        {
            string top = folder.RootFolderEntryId ?? throw new OperationOutcomeException(
                Com.MutationOutcome.Unchanged, "Outlook did not say where the top of '" + folder.StoreDisplayName + "' is. Nothing was changed.");
            string topId = OutlookIds.FolderIdFromEntryId(top) ?? top;
            (ComFolderDetail? created, string? error) = _gateway.Run(s =>
            {
                ComFolderDetail? d = s.TryCreateFolder(top, NotSearchableFolder.Name, out string? e);
                return (d, e);
            });
            made = created != null;
            if (created != null)
            {
                return RecordCreatedFolder(created, topId).FolderId;
            }

            return ExistingFolderIdOf(error) ?? throw DescribeCreateFolderFailure(error, topId, NotSearchableFolder.Name);
        }

        /// <summary>A plan and what lets it be carried out.</summary>
        private sealed class FixApproval
        {
            internal FixApproval(SearchFixPlan plan, string by, string? direction, string? codeSetAside)
            {
                Plan = plan;
                By = by;
                Direction = direction;
                CodeSetAside = codeSetAside;
            }

            internal SearchFixPlan Plan { get; }

            internal string By { get; }

            internal string? Direction { get; }

            /// <summary>Why a code passed beside the user's words was set aside; null when it fitted or none came.</summary>
            internal string? CodeSetAside { get; }
        }
    }
}
