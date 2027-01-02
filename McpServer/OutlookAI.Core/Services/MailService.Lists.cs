// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>The lists of accounts, signatures and folders, and changing a signature.</summary>
    public sealed partial class MailService
    {
        /// <summary>The accounts, and every mailbox with whether it is shared and whether the index holds it.</summary>
        public AccountsOutcome ListAccounts()
        {
            (IReadOnlyList<ComAccountInfo> accounts, IReadOnlyList<ComStoreDetail> stores) = _gateway.Run(s =>
                (s.GetAccounts(), s.GetStoreDetails()));
            string? mailboxOfUnopened = StoreOpenFailures.AccountOfUnopenedStore(stores, accounts);

            // Of the mailboxes as they are now, like the list itself. An index that does not answer leaves the flag unknown.
            ForgetMailboxLists();
            StoreIndexMap? map = null;
            bool indexAnswered = true;
            try
            {
                map = ReadStoreIndexMap(SearchIndexTimeoutSeconds, null);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                indexAnswered = false;
            }

            HashSet<string?> deliveryStores = new HashSet<string?>(accounts.Select(account => DeliveryStoreIdOf(account, stores)).Where(id => id != null));

            List<StoreView> storeViews = new List<StoreView>(stores.Count);
            IReadOnlyList<LeftOutMailbox> leftOut = LeftOut.Read();
            int[] keptEntryOf = StoreTwins.KeptEntryOf(stores);
            for (int position = 0; position < stores.Count; position++)
            {
                ComStoreDetail store = stores[position];
                if (store.OpenFailure != null)
                {
                    // A mailbox that did not open is listed too, so that it can be told about: by its label, without an
                    // ID, and with what Outlook said.
                    storeViews.Add(new StoreView
                    {
                        DisplayName = store.DisplayName,
                        NameUnreadable = true,
                        OpenFailure = StoreOpenFailures.Describe(store.OpenFailure),
                        MailboxOfAccount = mailboxOfUnopened,
                        LeftOutOfSearches = MarkIn(leftOut, store),
                    });
                    continue;
                }

                // Outlook calls a shared mailbox type 1 and "not cached" also when its mail is on this PC and in the
                // index. So whether the index has it says whether it can be searched, and not that flag. A mailbox of
                // another account of the profile is type 4.
                bool isDelegate = store.ExchangeStoreType == StoreTypes.DelegateMailbox && !deliveryStores.Contains(StoreIdOf(store));

                bool? inLocalIndex = null;
                if (indexAnswered)
                {
                    try
                    {
                        // The mail of a second view is in the index under the mailbox itself.
                        StoreIndexMatch? match = MatchOf(keptEntryOf[position] >= 0 ? stores[keptEntryOf[position]] : store, map);
                        inLocalIndex = map == null ? false : match == null ? null : IsInIndex(match, map, stores, SearchIndexTimeoutSeconds);
                    }
                    catch (Exception ex) when (ex is not OutOfMemoryException)
                    {
                        // The index did not answer, so this stays unknown.
                    }
                }

                bool onlineOnly = IsOnlineOnly(store.ExchangeStoreType, store.IsCachedExchange, inLocalIndex);

                storeViews.Add(new StoreView
                {
                    StoreId = StoreIdOf(store),
                    RootFolderId = OutlookIds.FolderIdFromEntryId(store.RootFolderEntryId),
                    DisplayName = store.DisplayName,

                    // The name here is only a label, and an app would read it as the name of the mailbox.
                    NameUnreadable = store.NameUnreadable ? true : (bool?)null,
                    IsDelegate = isDelegate,
                    IsCachedExchange = store.IsCachedExchange,
                    ExchangeStoreType = store.ExchangeStoreType,
                    OnlineOnly = onlineOnly,
                    LocallySearchable = inLocalIndex ?? !onlineOnly,
                    InLocalIndex = inLocalIndex,
                    LeftOutOfSearches = MarkIn(leftOut, store),

                    // A second view says whose it is. It is no mailbox of its own to search, and its storeId is that of
                    // the mailbox.
                    SecondViewOf = keptEntryOf[position] >= 0 ? stores[keptEntryOf[position]].DisplayName : null,
                });
            }

            return new AccountsOutcome
            {
                Accounts = accounts.Select(a => new AccountView
                {
                    SmtpAddress = a.SmtpAddress,
                    DisplayName = a.DisplayName,
                    DeliveryStore = a.DeliveryStoreDisplayName,
                    DeliveryStoreId = DeliveryStoreIdOf(a, stores),
                    OpenFailure = a.SmtpAddress == null && a.DisplayName == null && a.DeliveryStoreOpenFailure != null
                        ? "Outlook did not open this account (" + a.DeliveryStoreOpenFailure + ")"
                        : null,
                }).ToList(),
                Stores = storeViews,
            };
        }

        /// <summary>
        /// Whether a store is read from its server and not kept on this PC. A data file never is, nor a store Outlook
        /// calls cached, though the index may hold nothing of either - a file without mail, or a new account that
        /// Windows Search has not taken in yet. Of the rest, a store the index holds is on this PC whatever Outlook
        /// says, because it says "not cached" of a shared mailbox that is; and one of type 1 stays undecided, so not
        /// online only, while the index does not answer.
        /// </summary>
        internal static bool IsOnlineOnly(int? exchangeStoreType, bool? isCachedExchange, bool? inLocalIndex)
        {
            if (exchangeStoreType == StoreTypes.NotExchange || isCachedExchange == true)
            {
                return false;
            }

            return inLocalIndex.HasValue ? !inLocalIndex.Value : isCachedExchange == false && exchangeStoreType != StoreTypes.DelegateMailbox;
        }

        /// <summary>
        /// What list_signatures answers: each Outlook profile with its accounts and their default signatures, the
        /// folder of the signatures, the policy, roaming, and every signature with its formats and pictures, or with
        /// <paramref name="name"/> that one in full. It comes from the disk and the registry. Outlook is asked only for
        /// the name of its profile, and only when it runs.
        /// </summary>
        public SignaturesOutcome ListSignatures(string? name = null)
        {
            SignatureEnvironment environment = SignatureEnvironment.ReadCurrent();
            string? running = TryReadRunningProfile(out string? runningNote);
            return SignatureListing.Build(environment, running, runningNote, name);
        }

        /// <summary>
        /// The profile that Outlook has open, or null and the reason. Outlook is asked only when it runs, and only for
        /// a short time.
        /// </summary>
        private string? TryReadRunningProfile(out string? note)
        {
            if (!ComGateway.IsOutlookRunning())
            {
                note = "Outlook is not running, so no profile is open: the draft tools will use the profile it starts with - "
                    + "the default profile, unless it is started on another.";
                return null;
            }

            try
            {
                string profile = _gateway.Run(s => s.GetProfileName(), HealthProbeBudgetMs);
                note = null;
                return string.IsNullOrWhiteSpace(profile) ? null : profile;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                note = "Outlook is running but did not say which profile it has open (" + Com.OutlookBusyException.ShortReason(ex) + "); the draft tools "
                    + "read it again when they compose.";
                return null;
            }
        }

        /// <summary>
        /// What manage_signature does: makes, changes and deletes a signature and sets defaults, each after a backup
        /// and where policy and roaming allow it. It uses the disk and the registry and never Outlook. When the line
        /// for the audit log cannot be written the call fails, and its message says what was done. A change that
        /// stopped half way has its line too.
        /// </summary>
        public ManageSignatureOutcome ManageSignature(ManageSignatureRequest request)
        {
            return ManageSignature(() => SignatureManager.Manage(request));
        }

        /// <summary>The same for a change that is given, so that a test can write in a folder of its own.</summary>
        internal static ManageSignatureOutcome ManageSignature(Func<ManageSignatureOutcome> change)
        {
            ManageSignatureOutcome outcome;
            try
            {
                outcome = change();
            }
            catch (SignatureChangeException stopped)
            {
                try
                {
                    AuditSignatureChange(stopped.Done, stopped);
                }
                catch (InvalidOperationException ex)
                {
                    throw new OperationOutcomeException(
                        stopped.Outcome, stopped.Message + " And the audit line could not be written: " + ex.Message, stopped);
                }

                throw;
            }

            try
            {
                AuditSignatureChange(outcome, null);
            }
            catch (InvalidOperationException ex)
            {
                throw new OperationOutcomeException(
                    Com.MutationOutcome.Applied,
                    "The signature operation succeeded (" + outcome.Action + " '" + outcome.Name + "'"
                    + (outcome.BackupPath != null ? ", backup at " + outcome.BackupPath : string.Empty)
                    + ") but the audit line could not be written: " + ex.Message, ex);
            }

            return outcome;
        }

        /// <summary>The line for one change: what it did, and where it stopped when it did not end well.</summary>
        private static void AuditSignatureChange(ManageSignatureOutcome outcome, SignatureChangeException? stopped)
        {
            Audit.AuditLog.Append(
                "manage_signature",
                ("action", outcome.Action),
                ("name", outcome.Name),
                ("filesWritten", outcome.FilesWritten?.Count.ToString(CultureInfo.InvariantCulture)),
                ("formatsWritten", outcome.FormatsWritten != null ? string.Join("+", outcome.FormatsWritten) : null),
                ("picturesAdded", outcome.PicturesAdded?.Count.ToString(CultureInfo.InvariantCulture)),
                ("picturesReplaced", outcome.PicturesReplaced?.Count.ToString(CultureInfo.InvariantCulture)),
                ("picturesRemoved", outcome.PicturesRemoved?.Count.ToString(CultureInfo.InvariantCulture)),
                ("replacements", outcome.Replacements?.Count.ToString(CultureInfo.InvariantCulture)),
                ("filesDeleted", outcome.FilesDeleted?.Count.ToString(CultureInfo.InvariantCulture)),
                ("backupPath", outcome.BackupPath),
                ("profile", outcome.Profile),
                ("defaultAccount", outcome.DefaultSetForAccount),
                ("defaultScope", outcome.DefaultSetScope),
                ("defaultsChanged", Describe(outcome.DefaultsChanged)),
                ("defaultsCleared", Describe(outcome.DefaultsCleared)),
                ("stoppedPartWay", stopped?.InnerException?.GetType().Name),
                ("outcome", stopped?.Outcome));
        }

        /// <summary>Default changes for the audit line: account@profile:scope=value, ';'-separated.</summary>
        private static string? Describe(IReadOnlyList<SignatureDefaultChange>? changes)
        {
            return changes == null || changes.Count == 0
                ? null
                : string.Join(";", changes.Select(c => c.Account + "@" + c.Profile + ":" + c.Scope + "=" + (c.Now ?? "(none)")));
        }

        /// <summary>
        /// One page of list_folders: the folders from <paramref name="offset"/> on, as far as an answer has room for them
        /// (<see cref="ContactAnswerChars"/>), and whether more come after them.
        /// </summary>
        public static FoldersOutcome PageFolders(ComFolderTree tree, int offset, IReadOnlyList<ComStoreDetail>? stores = null)
        {
            if (tree == null)
            {
                throw new ArgumentNullException(nameof(tree));
            }

            if (offset < 0)
            {
                offset = 0;
            }

            IReadOnlyList<ComFolderInfo> folders = tree.Folders;
            PageWindow window = PageWindow.Of(folders.Count, offset, FoldersThatFit(folders, offset));
            List<ComFolderInfo> page = new List<ComFolderInfo>(window.Count);
            for (int i = window.Start; i < window.End; i++)
            {
                page.Add(folders[i]);
            }

            // One block for each mailbox, by its id: two can have one name.
            List<StoreFoldersView> byStore = page
                .GroupBy(f => (Name: f.StoreDisplayName, Id: StoreIdForWalkedFolder(f, tree, stores)))
                .Select(g => (g.Key, Store: StoreOfWalkedFolder(g.First(), tree), Folders: g))
                .Select(g => new StoreFoldersView
                {
                    StoreId = g.Key.Id,

                    // The parent_id for a folder at the top of this store.
                    RootFolderId = OutlookIds.FolderIdFromEntryId(g.Store?.RootFolderEntryId),
                    Store = g.Key.Name,

                    // The name here is only a label, and an app would read it as the name of the mailbox.
                    NameUnreadable = g.Store?.NameUnreadable == true ? true : (bool?)null,
                    Folders = g.Folders.Select(f => new FolderView
                    {
                        FolderId = OutlookIds.FolderIdFromEntryId(f.EntryId),
                        Path = f.Path,
                        Items = f.ItemCount,
                        Unread = f.UnreadCount,
                    }).ToList(),
                })
                .ToList();

            // More pages is one reason for folders to be missing here. The walk itself can also have stopped early, and
            // then no page holds the rest.
            bool morePages = window.HasMore;
            return new FoldersOutcome
            {
                Stores = byStore,
                FolderTotal = folders.Count,
                Offset = offset > 0 ? offset : (int?)null,
                Truncated = morePages || tree.WalkCapReached || tree.NotRead.Count > 0,

                // No next page for folders the walk did not reach: another walk would stop at the same place.
                NextOffset = window.NextOffset,
                WalkCapReached = tree.WalkCapReached ? true : (bool?)null,
                FoldersNotRead = NotReadView.Of(tree.NotRead),
                StoresUnnamed = tree.StoresUnnamed > 0 ? tree.StoresUnnamed : (int?)null,
                StoresUnopened = UnopenedStoreLines(tree.StoresUnopened),
                Advice = DescribeFolderListingCoverage(
                    tree.WalkCapReached, tree.NotRead.Count, tree.StoresUnnamed, UnopenedStoreLines(tree.StoresUnopened)),
            };
        }

        /// <summary>
        /// How many folders from <paramref name="offset"/> on fit in an answer: one in any case. A folder takes about 120 characters
        /// beside its path, and the line of a mailbox about 250.
        /// </summary>
        private static int FoldersThatFit(IReadOnlyList<ComFolderInfo> folders, int offset)
        {
            int chars = 0;
            int fits = 0;
            for (int i = offset; i < folders.Count; i++, fits++)
            {
                bool first = fits == 0 || folders[i].StoreDisplayName != folders[i - 1].StoreDisplayName;
                chars += CharsInAnswer(folders[i].Path) + 120 + (first ? 250 : 0);
                if (chars > ContactAnswerChars && fits > 0)
                {
                    break;
                }
            }

            return Math.Max(1, fits);
        }

        /// <summary>
        /// Each store of <paramref name="unopened"/> as its label and what it answered; null for none.
        /// </summary>
        internal static IReadOnlyList<string>? UnopenedStoreLines(IReadOnlyList<ComStoreRoot>? unopened)
        {
            return unopened == null || unopened.Count == 0
                ? null
                : unopened.Select(s => StoreOpenFailures.Line(s.DisplayName, s.OpenFailure)).ToList();
        }

        /// <summary>
        /// What list_folders says of folders it could not list: a sentence for each reason, with what helps.
        /// </summary>
        public static IReadOnlyList<string>? DescribeFolderListingCoverage(
            bool walkCapReached, int foldersNotRead, int storesUnnamed, IReadOnlyList<string>? storesUnopened = null)
        {
            List<string> advice = new List<string>();
            if (storesUnopened != null && storesUnopened.Count > 0)
            {
                advice.Add("INCOMPLETE LISTING - " + storesUnopened.Count.ToString(CultureInfo.InvariantCulture)
                    + " store(s) would not open, so their folders are not in this tree: " + string.Join("; ", storesUnopened)
                    + ". outlook_health names them; list again once Outlook can open them.");
            }

            if (walkCapReached)
            {
                advice.Add("INCOMPLETE LISTING - the folder walk stopped at its "
                    + FolderWalkAbsoluteCap.ToString(CultureInfo.InvariantCulture)
                    + "-folder cap, so folders (and possibly whole stores, which are walked one after another) are "
                    + "missing from this tree. Paging cannot reach them, so list one store at a time with store_id.");
            }

            if (foldersNotRead > 0)
            {
                advice.Add("INCOMPLETE LISTING - Outlook did not open "
                    + (foldersNotRead == 1 ? "a folder" : foldersNotRead.ToString(CultureInfo.InvariantCulture) + " folders")
                    + ", so what is in " + (foldersNotRead == 1 ? "it" : "them") + " is missing from this tree. foldersNotRead says where and "
                    + "why. List again later; if it stays, tell the user.");
            }

            if (storesUnnamed > 0)
            {
                advice.Add(storesUnnamed.ToString(CultureInfo.InvariantCulture)
                    + " store(s) would not report a display name and are listed under '" + StoreNaming.UnnamedStorePrefix
                    + "N)' labels (nameUnreadable: true). Their folders are real and are listed, and each store's "
                    + "storeId addresses it like any other - the LABEL is only something to read.");
            }

            return advice.Count == 0 ? null : advice;
        }
    }
}
