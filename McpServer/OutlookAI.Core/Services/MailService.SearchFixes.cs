// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services.SearchFixes;

namespace OutlookAI.Core.Services
{
    // fix_search: the repairs a refused search names. This is the frame around them: it holds each repair back once,
    // for the user's yes, and writes the audit log. What a repair looks at and changes is in Services/SearchFixes.
    public sealed partial class MailService
    {
        /// <summary>The audit line written before a repair starts, with what approved it.</summary>
        internal const string FixStartedOperation = "fix_search_started";

        /// <summary>The audit line of what a repair came to.</summary>
        internal const string FixOperation = SearchFixNames.Tool;

        /// <summary>The audit line of a call that was refused: nothing was changed.</summary>
        internal const string FixRefusedOperation = "fix_search_refused";

        /// <summary>The audit line of a call that was held back once: nothing was changed, and with its code the same call goes through.</summary>
        internal const string FixHeldBackOperation = "fix_search_held_back";

        /// <summary>What a repair is held back with, after what it would do.</summary>
        internal const string FixAskFirst = "Tell the user this and ask whether to do it, unless they already asked for it.";

        /// <summary>The same for a move of more mails than a refusal names: words given up front cover mails the user was told of one by one.</summary>
        internal const string FixAskAllTheSame =
            "Tell the user this, with the number and the warning, and ask whether to do it, also when they told you before to repair "
            + "without asking: that was about mails they were told of one by one.";

        private readonly object _fixGate = new object();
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
                new KeepAllMail(this, WindowsRegistry.Live),
                new LeaveMailboxOut(this),
            };
            set => _searchFixes = value;
        }

        /// <summary>
        /// Carries out one repair of the search. The first call is held back once (<see cref="HeldBackOnce"/>): nothing is changed,
        /// and the answer says what would happen, to how many mails and where they go, so that the user can be asked. The same call
        /// sent again with the code of that answer carries it out. The repair looks for itself at every call, and what it finds is part of
        /// the call: when that has changed since, the call is held back anew, with another code.
        /// <para>
        /// With the user's own words, telling the AI to repair without asking, one call carries it out and the words go into the
        /// audit log. A repair that reaches further than such words can have meant (<see cref="SearchFixPlan.AlwaysAsks"/>) is held
        /// back once all the same, and one that only takes an earlier one back never is. Refusals throw
        /// <see cref="SearchFixRefusedException"/>, one for something that comes by itself only after it was waited for as a search does.
        /// </para>
        /// </summary>
        public SearchFixOutcome FixSearch(SearchFixRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            ISearchFix fix = FixNamed(request);
            string? direction = SendApproval.NormaliseUserDirection(request.UserDirection);
            using HeldBackOnce.Attempt attempt = _heldBack.Begin(request.HeldBackCode);
            try
            {
                SearchFixPlan plan = WaitingForWhatComes(() => fix.Plan(request));
                string call = Key(SearchFixNames.Tool, fix.Name, plan.Target, plan.State);
                string approvedBy = !plan.NeedsYes ? "not_needed"
                    : direction != null && !plan.AlwaysAsks ? "user_direction"
                    : attempt.HoldBack(call) is string code ? throw HoldBack(fix, plan, direction, code)
                    : HeldBackException.CodeArgument;
                SearchFixOutcome outcome = CarryOut(fix, request, new FixApproval(plan, approvedBy, direction));
                attempt.WentThrough(call);
                return outcome;
            }
            catch (SearchFixRefusedException ex)
            {
                AuditFixNotDone(FixRefusedOperation, fix, request.FolderId ?? request.StoreId, ex.Reason, direction);
                throw;
            }
        }

        private static HeldBackException HoldBack(ISearchFix fix, SearchFixPlan plan, string? direction, string code)
        {
            AuditFixNotDone(FixHeldBackOperation, fix, plan.Target, null, direction);
            return new HeldBackException(
                "nothing was changed yet, because a repair of the search is the user's to decide. " + plan.WhatHappens + " "
                + (plan.AlwaysAsks ? FixAskAllTheSame : FixAskFirst), code);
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

            // What the repair does not look at could name another mailbox than the one it changes.
            bool inAFolder = string.Equals(fix.Name, SearchFixNames.MoveUnreadableMail, StringComparison.Ordinal);
            bool inAMailbox = !inAFolder && !string.Equals(fix.Name, SearchFixNames.RestartWindowsSearch, StringComparison.Ordinal);
            string? tooMuch = !inAFolder && !string.IsNullOrWhiteSpace(request.FolderId) ? "folder_id"
                : !inAMailbox && !string.IsNullOrWhiteSpace(request.StoreId) ? "store_id"
                : null;
            if (tooMuch != null)
            {
                throw new ArgumentException(
                    fix.Name + " takes " + (inAFolder ? "folder_id and no store_id" : inAMailbox ? "store_id and no folder_id" : "neither folder_id nor store_id")
                    + ". Nothing was changed.",
                    tooMuch);
            }

            return fix;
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

                outcome.UserDirection = approval.Direction;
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
        /// A call that changed nothing, because it was refused or held back. Best effort, since nothing was changed whether or not
        /// this line is written, and an unwritable audit log is reported by outlook_health.
        /// </summary>
        private static void AuditFixNotDone(string operation, ISearchFix fix, string? target, string? reason, string? direction)
        {
            try
            {
                Audit.AuditLog.Append(
                    operation,
                    ("fix", fix.Name),
                    ("target", target),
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

            return ExistingFolderIdOf(error) ?? throw CreateFolderFailure(error, topId, NotSearchableFolder.Name);
        }

        /// <summary>A plan and what lets it be carried out.</summary>
        private sealed class FixApproval
        {
            internal FixApproval(SearchFixPlan plan, string by, string? direction)
            {
                Plan = plan;
                By = by;
                Direction = direction;
            }

            internal SearchFixPlan Plan { get; }

            internal string By { get; }

            internal string? Direction { get; }
        }
    }
}
