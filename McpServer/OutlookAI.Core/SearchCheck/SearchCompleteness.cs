// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>
    /// Whether a search can find every mail, per folder and per mailbox. A mailbox takes the highest
    /// value among its folders, so the order is from "answer" to "nothing can be said".
    /// </summary>
    public enum SearchVerdict
    {
        /// <summary>Outlook and the index hold the same number of mails, or Outlook holds none.</summary>
        Complete = 0,

        /// <summary>
        /// The index holds more than Outlook, whether Windows is working or done: entries of mail that is gone. They can stay
        /// for weeks. No mail is known to be missing, and one can be hidden behind them; <see cref="MissingMails"/> tells.
        /// </summary>
        MoreInIndex = 1,

        /// <summary>Windows is done, and mails are missing: it cannot read them.</summary>
        UnreadableMails = 2,

        /// <summary>Mails are missing, and Windows is still working on it or may not have heard of it yet.</summary>
        Behind = 3,

        /// <summary>
        /// Windows Search did not say in time what it is doing, so it can be standing still behind any numbers. Asking again
        /// is all there is to do: a busy PC is late too.
        /// </summary>
        NoAnswer = 4,

        /// <summary>
        /// Windows Search does not run, was paused or is stuck. No numbers prove anything then, equal ones included: of a
        /// folder in which three mails went and three others came the index still holds the first three.
        /// </summary>
        Stopped = 5,

        /// <summary>The comparison would prove nothing: the mailbox or the count has an obstacle.</summary>
        CannotJudge = 6,
    }

    /// <summary>One folder as Outlook counts it.</summary>
    public sealed class OutlookFolderCount
    {
        public OutlookFolderCount(
            string path, string name, string? entryId, long? items, long? foundWithNewMail = null, bool isMailFolder = true, bool readWhole = false,
            bool isSyncIssues = false, bool isOutbox = false)
        {
            IsOutbox = isOutbox;
            IsSyncIssues = isSyncIssues;
            ReadWhole = readWhole;
            IsMailFolder = isMailFolder;
            Path = path ?? throw new ArgumentNullException(nameof(path));
            Name = name ?? throw new ArgumentNullException(nameof(name));
            EntryId = OutlookIds.LastingFolderId(entryId);
            Items = items;
            FoundWithNewMail = foundWithNewMail;
        }

        /// <summary>Path below the store: <c>Inbox/Sub</c>.</summary>
        public string Path { get; }

        /// <summary>The folder's own name, by which a shared mailbox's folder is filed in the index.</summary>
        public string Name { get; }

        public string? EntryId { get; }

        /// <summary>Items in the folder itself (PR_CONTENT_COUNT); null when it would not read.</summary>
        public long? Items { get; }

        /// <summary>
        /// What a search finds in this folder: the index's older mails and the newer ones its new-mail check read from
        /// Outlook itself (<see cref="NewMailRead"/>). Null where no such check read anything in the folder, as in
        /// outlook_health: then a search finds what the index holds.
        /// </summary>
        public long? FoundWithNewMail { get; }

        /// <summary>
        /// True when <see cref="FoundWithNewMail"/> is the whole folder, read from Outlook itself: the index has no part
        /// in it then, and a search leaves out what the index holds of it.
        /// </summary>
        public bool ReadWhole { get; }

        /// <summary>
        /// False for a folder of contacts, appointments and the like. It is not compared; it is known, so that what the
        /// index holds of it is no leftover.
        /// </summary>
        public bool IsMailFolder { get; }

        /// <summary>Whether it is "Sync Issues" or stands below it; see <see cref="MailboxToJudge.SyncIssues"/>.</summary>
        internal bool IsSyncIssues { get; }

        /// <summary>
        /// Whether it is the Outbox. A search reads the mails that wait there from Outlook itself, as far as their table goes, and says
        /// so (<see cref="SearchRefusalTexts.OfWaitingMail"/>). Windows Search may never take one of them in, so the folder is not
        /// compared, never makes a search refuse, and nothing the index holds of it is a hit.
        /// </summary>
        internal bool IsOutbox { get; }

        /// <summary>
        /// False for a folder that is there only because the index files it as one with a folder that was asked for
        /// (<see cref="MailboxToJudge.FiledWithThem"/>).
        /// </summary>
        internal bool IsAskedFor { get; set; } = true;

        /// <summary>Whether what the index holds of it can be a hit: it was asked for, holds something, and is not taken from Outlook alone.</summary>
        internal bool GivesHits => IsAskedFor && Items != 0 && !ReadWhole && !IsOutbox;

        /// <summary>The path of the folder it stands in; null for one at the top of the mailbox. By the name, which can hold a <c>/</c>.</summary>
        internal string? Above => Path.Length > Name.Length ? Path.Substring(0, Path.Length - Name.Length - 1) : null;

        /// <summary>The same folder with other numbers.</summary>
        internal OutlookFolderCount With(long? items, long? foundWithNewMail, bool readWhole = false)
        {
            return new OutlookFolderCount(Path, Name, EntryId, items, foundWithNewMail, IsMailFolder, readWhole, IsSyncIssues, IsOutbox) { IsAskedFor = IsAskedFor };
        }
    }

    /// <summary>One mailbox to judge.</summary>
    public sealed class MailboxToJudge
    {
        public string Name { get; set; } = string.Empty;

        /// <summary>Its ID as the tools show it.</summary>
        public string? StoreId { get; set; }

        /// <summary>Outlook's own store id, by which its folders are counted.</summary>
        internal string? StoreEntryId { get; set; }

        /// <summary>
        /// Whether no account delivers to it, as with a shared mailbox: then how much of it Outlook keeps goes by the account
        /// that opened it, and it has no setting of its own.
        /// </summary>
        internal bool NoAccountOfItsOwn { get; set; }

        /// <summary>Whether a policy sets for every account how much of it Outlook keeps, so that the account's own setting does nothing.</summary>
        internal bool PeriodByPolicy { get; set; }

        /// <summary>
        /// The sentence every answer over it carries while Outlook can still be fetching its older mail, some days after it was set
        /// to keep all of it; null otherwise.
        /// </summary>
        internal string? StillComing { get; set; }

        /// <summary>Whether its server was to say how much it holds, and did not: then nobody knows whether all of it is on this PC.</summary>
        internal bool ServerDidNotSay { get; set; }

        /// <summary>Its place in the profile's list, which tells a mailbox from its second view.</summary>
        internal int? ProfilePosition { get; set; }

        /// <summary>
        /// From when on the new-mail check read its folders whole; null when it read nothing there. Older mail is the index's
        /// to hold, and so are the entries of mail that is gone among it.
        /// </summary>
        internal DateTime? NewMailFromUtc { get; set; }

        /// <summary>
        /// Outlook's own folder "Sync Issues" and those below it, which hold its logs and the copies of conflicts. A search of the
        /// whole mailbox leaves them out, and so does its count; one that names such a folder treats it as any other. Not among
        /// them is a folder the index files as one with a folder of the user's that holds something: the two are counted and searched
        /// together, and only what is missing from the user's counts (<see cref="LeavesOutFolder"/>).
        /// Whether they are left out at all is decided where Outlook counts the folders (<see cref="OutlookAI.Core.Com.ComFolderCount.IsSyncIssues"/>).
        /// </summary>
        internal IReadOnlyList<OutlookFolderCount> SyncIssues { get; set; } = Array.Empty<OutlookFolderCount>();

        /// <summary>How many items stand in <see cref="SyncIssues"/>, by Outlook's number or by the index's, whichever is higher.</summary>
        internal long ItemsInSyncIssues(IndexFolderCounts? index)
        {
            return Math.Max(
                SyncIssues.Sum(f => f.Items ?? 0), IndexStore == null || index == null ? 0 : SyncIssues.Sum(f => index.CountOf(IndexStore, IndexPathOf(f))));
        }

        /// <summary>The index store its mail is filed under - for a shared mailbox, that of the account which opened it.</summary>
        public StoreScopeInfo? IndexStore { get; set; }

        /// <summary>How many items the index holds of it, whatever folders are asked about.</summary>
        internal long HeldInAll { get; set; }

        /// <summary>
        /// The name the index files its folders under, flat, below the account that opened it: <c>mailbox/folder</c>. That
        /// is a shared mailbox's place. Null for a mailbox with a place of its own.
        /// </summary>
        public string? FiledAs { get; set; }

        /// <summary>
        /// Whether the index has mail below an account under this mailbox's name and nothing says whose: two accounts hold it, or
        /// another open mailbox has the name too and the numbers do not tell the two apart (<see cref="MailboxesOfOneName"/>).
        /// </summary>
        internal bool NotToldApart { get; set; }

        /// <summary>Whether what the index has under this mailbox's name is that of another open mailbox, and nothing of this one.</summary>
        internal bool NamesakeInTheIndex { get; set; }

        /// <summary>
        /// The names of the shared mailboxes Outlook has open, whether or not they are judged too. The index files their
        /// folders below the account that opened them, so what it holds under such a name is not that account's own.
        /// </summary>
        public IReadOnlyCollection<string> SharedMailboxes { get; set; } = Array.Empty<string>();

        /// <summary>Why it cannot be judged; empty when it can.</summary>
        public IReadOnlyList<MailboxObstacle> Obstacles { get; set; } = Array.Empty<MailboxObstacle>();

        /// <summary>
        /// Why mail of it can be on its server alone, where it is judged by what is on this PC all the same (<see cref="MailboxReadiness.IsGap"/>).
        /// </summary>
        internal IReadOnlyList<MailboxObstacle> Gaps { get; set; } = Array.Empty<MailboxObstacle>();

        /// <summary>
        /// Why not all of its folders were read (<see cref="MailboxObstacle.FoldersNotAllRead"/>, <see cref="MailboxObstacle.FoldersStayUnread"/>), or what a mailbox Outlook does not
        /// open answered (<see cref="MailboxObstacle.NotOpened"/>); null when they were.
        /// </summary>
        public string? FoldersNotReadBecause { get; set; }

        /// <summary>The folders in scope of which its server holds mail that is not on this PC (<see cref="ServerCounts"/>).</summary>
        internal IReadOnlyList<ServerShortFolder> OnServerOnly { get; set; } = Array.Empty<ServerShortFolder>();

        /// <summary>
        /// The reason that goes with an obstacle: why not all folders were read or the mailbox did not open, how many mails its
        /// server alone has, and where most of them are, or whose mail the index has under its name; null for the others.
        /// </summary>
        internal string? BecauseOf(MailboxObstacle obstacle)
        {
            if (obstacle == MailboxObstacle.SharedNotInTheIndex)
            {
                return NamesakeInTheIndex ? "what it has under that name is another mailbox's" : null;
            }

            if (obstacle != MailboxObstacle.NotAllHereYet)
            {
                return FoldersNotReadBecause;
            }

            ServerShortFolder most = MostOnServer;
            return "its server holds " + Count(OnServerOnly.Sum(f => f.Missing)) + " more, " + MostlyIn + " (" + Number(most.Here) + " of " + Number(most.OnServer) + " are here)";
        }

        /// <summary>How many of its mails are on the server alone, and where most of them are: "1,254 mails of 'Name', most of them in 'Inbox'".</summary>
        internal string MailOnServerOnly => Count(OnServerOnly.Sum(f => f.Missing)) + " of '" + Name + "', " + MostlyIn;

        /// <summary>The folder most of that mail is in, when Outlook does not have that folder itself; null when it does.</summary>
        internal string? FolderNotInOutlook => OnServerOnly.Count > 0 && !MostOnServer.IsInOutlook ? MostOnServer.Path : null;

        private ServerShortFolder MostOnServer => OnServerOnly.OrderByDescending(f => f.Missing).First();

        private string MostlyIn => (OnServerOnly.Count == 1 ? string.Empty : "most of them ") + "in '" + MostOnServer.Path + "'";

        private static string Number(long mails) => mails.ToString("N0", CultureInfo.InvariantCulture);

        private static string Count(long mails) => Number(mails) + (mails == 1 ? " mail" : " mails");

        /// <summary>What could not be established of it and is no obstacle; null when there is nothing to say.</summary>
        public string? NotEstablished { get; set; }

        /// <summary>
        /// Its folders as Outlook counts them: the folders in scope, those the index files as one with them, and no others.
        /// </summary>
        public IReadOnlyList<OutlookFolderCount> Folders
        {
            get => _folders;
            set => (_folders, _byId) = (value, null);
        }

        private IReadOnlyList<OutlookFolderCount> _folders = Array.Empty<OutlookFolderCount>();
        private ILookup<string?, OutlookFolderCount>? _byId;

        /// <summary>Those of <see cref="Folders"/> with this id. Asked of every folder and every missing mail, so not by going through them.</summary>
        private IEnumerable<OutlookFolderCount> FoldersOf(string folderEntryId) =>
            (_byId ??= _folders.ToLookup(f => (string?)f.EntryId, OutlookIds.OneFolder))[folderEntryId];

        /// <summary>
        /// Where every folder was read to find the ones that were asked for: the paths in the index of all others. What the index holds
        /// at such a path is no hit, unless one that was asked for has that path too.
        /// </summary>
        internal IReadOnlyCollection<string> PathsOfTheOthers { get; set; } = Array.Empty<string>();

        /// <summary>
        /// The folders nobody asked for whose mail can be among the hits: the index files them as one with a folder that was asked for,
        /// and does not say whose a hit is.
        /// </summary>
        internal IEnumerable<OutlookFolderCount> FiledWithThem => Folders.Where(f => !f.IsAskedFor && f.Items != 0 && !f.IsOutbox
            && Folders.Any(own => own.GivesHits && string.Equals(IndexPathOf(own), IndexPathOf(f), StringComparison.OrdinalIgnoreCase)));

        /// <summary>
        /// True when <see cref="Folders"/> is the whole mailbox. Only then is a folder the index holds and Outlook does
        /// not a leftover; otherwise it is simply out of scope.
        /// </summary>
        public bool WholeMailbox { get; set; } = true;

        /// <summary>The folder's path in the index, below its store.</summary>
        public string IndexPathOf(OutlookFolderCount folder)
        {
            return FiledAs != null ? FiledAs + "/" + folder.Name : folder.Path;
        }

        /// <summary>The folder a search asks for, by its path and as an address of the index spells that; null for a whole mailbox.</summary>
        internal (string Path, string Address)? AskedFor { get; set; }

        /// <summary>
        /// A path below the store as an address of the index spells it: each folder's name encoded, and a <c>/</c> between two. A name can hold
        /// a <c>/</c> too, so the names come from the folders themselves and not from the path. Null where one of them is not known.
        /// </summary>
        internal string? AddressOf(string path)
        {
            if (AskedFor is (string asked, string address) && string.Equals(asked, path, StringComparison.OrdinalIgnoreCase))
            {
                return address;
            }

            OutlookFolderCount? folder = Folders.FirstOrDefault(f => string.Equals(f.Path, path, StringComparison.OrdinalIgnoreCase));
            string? parent = folder?.Above == null ? null : AddressOf(folder.Above);
            return folder == null || (folder.Above != null && parent == null) ? null
                : (parent == null ? string.Empty : parent + "/") + MapiUrlSegment.Encode(folder.Name);
        }

        /// <summary>
        /// Whether a search leaves out what the index holds at this path, as <see cref="SyncIssues"/>. It is no hit, nor the leftover of a
        /// folder that is gone.
        /// </summary>
        internal bool LeavesOut(string indexPath)
        {
            return SyncIssues.Any(f => string.Equals(IndexPathOf(f), indexPath, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Whether a search leaves out this one of <see cref="Folders"/>, which the index files as one with a folder of the user's. What the index
        /// holds of the two is searched all the same, because an entry does not say which of them it stands in.
        /// </summary>
        internal bool LeavesOutFolder(string folderEntryId)
        {
            return WholeMailbox && FoldersOf(folderEntryId).Any(f => f.IsSyncIssues);
        }

        /// <summary>The path in Outlook of one of its folders; <paramref name="otherwise"/> for an id it does not know.</summary>
        internal string PathOf(string folderEntryId, string otherwise)
        {
            return FoldersOf(folderEntryId).FirstOrDefault()?.Path ?? otherwise;
        }
    }

    /// <summary>One folder's verdict.</summary>
    public sealed class FolderVerdict
    {
        private readonly IReadOnlyDictionary<string, MailboxToJudge> _mailboxOf;

        internal FolderVerdict(
            string path, IReadOnlyDictionary<string, MailboxToJudge> folders, long? inOutlook, long inIndex, SearchVerdict verdict, TimeSpan stood,
            string? indexPath = null, long? held = null, bool readWhole = false, bool withNewMail = false)
        {
            WithNewMail = withNewMail;
            IndexPath = indexPath ?? path;
            Held = held ?? inIndex;
            ReadWhole = readWhole;
            Stood = stood;
            Path = path;
            _mailboxOf = folders;
            FolderEntryIds = folders.Keys.ToList();
            InOutlook = inOutlook;
            InIndex = inIndex;
            Verdict = verdict;
        }

        /// <summary>The folder's path in Outlook, or in the index when Outlook has no such folder any more.</summary>
        public string Path { get; }

        /// <summary>
        /// The Outlook folders behind this one count: more than one when the index files folders of one name together -
        /// a shared mailbox's, or two of one name side by side. None when Outlook has no such folder any more.
        /// </summary>
        public IReadOnlyList<string> FolderEntryIds { get; }

        /// <summary>The mailbox one of <see cref="FolderEntryIds"/> stands in: Outlook opens a folder by its mailbox and its id.</summary>
        internal MailboxToJudge MailboxOf(string folderEntryId) => _mailboxOf[folderEntryId];

        /// <summary>Items in Outlook; null when it would not read.</summary>
        public long? InOutlook { get; }

        /// <summary>Items in the index, and those a search read from Outlook itself.</summary>
        public long InIndex { get; }

        /// <summary>Its path in the index, below its index store.</summary>
        internal string IndexPath { get; }

        /// <summary>What the index holds of it by itself.</summary>
        internal long Held { get; }

        /// <summary>Whether <see cref="InIndex"/> is the index's older mail and what the new-mail check read, and not <see cref="Held"/>.</summary>
        internal bool WithNewMail { get; }

        /// <summary>Whether a search takes this folder from Outlook alone (<see cref="OutlookFolderCount.ReadWhole"/>).</summary>
        internal bool ReadWhole { get; }

        /// <summary>How long the two numbers have stood apart like this while Windows Search was idle.</summary>
        public TimeSpan Stood { get; }

        public SearchVerdict Verdict { get; }
    }

    /// <summary>One mailbox's verdict.</summary>
    public sealed class MailboxVerdict
    {
        internal MailboxVerdict(MailboxToJudge mailbox, SearchVerdict verdict, IReadOnlyList<FolderVerdict> folders, IReadOnlyList<FolderVerdict>? setAside = null)
        {
            Mailbox = mailbox;
            Verdict = verdict;
            Folders = folders;
            SetAside = setAside ?? Array.Empty<FolderVerdict>();
        }

        public MailboxToJudge Mailbox { get; }

        /// <summary>The verdict: the highest among its folders, or <see cref="SearchVerdict.CannotJudge"/>.</summary>
        public SearchVerdict Verdict { get; }

        /// <summary>Its folders, each index folder once, without <see cref="SetAside"/>.</summary>
        public IReadOnlyList<FolderVerdict> Folders { get; }

        /// <summary>
        /// <see cref="NotSearchableFolder"/> and those below it. A search covers them like any other folder, because a move can be what
        /// brings a mail into the index. A mail that is missing there keeps nobody from an answer: the answer says how many are, and
        /// neither <see cref="Verdict"/> nor the sums below go by them.
        /// </summary>
        internal IReadOnlyList<FolderVerdict> SetAside { get; }

        /// <summary>Everything a search covers.</summary>
        internal IEnumerable<FolderVerdict> Searched => Folders.Concat(SetAside);

        /// <summary>Items in Outlook, over the folders that read.</summary>
        public long InOutlook => Folders.Sum(f => f.InOutlook ?? 0);

        public long InIndex => Folders.Sum(f => f.InIndex);

        /// <summary>Mails Outlook holds and the index does not, summed per folder so that no leftover hides one elsewhere.</summary>
        public long Missing => Folders.Sum(f => Math.Max(0, (f.InOutlook ?? 0) - f.InIndex));

        /// <summary>Entries of the index Outlook holds no mail for, summed per folder.</summary>
        public long Leftover => Folders.Sum(f => f.InOutlook.HasValue ? Math.Max(0, f.InIndex - f.InOutlook.Value) : 0);
    }

    /// <summary>
    /// Decides whether a search can find everything, from what Outlook counted, what the index counted and what Windows Search is doing.
    /// It compares numbers, so a leftover entry and a missing mail in one folder cancel out. The lookup that names a folder's missing
    /// mails (<see cref="MissingMails"/>) sees both.
    /// </summary>
    public static class SearchCompleteness
    {
        /// <summary>
        /// One verdict per mailbox, in the order given. <paramref name="stoodFor"/> says for a folder - by a key of its
        /// own, with its number in Outlook and in the index - how long the two have stood apart like this while Windows
        /// Search was idle (<see cref="DifferenceWatch"/>).
        /// </summary>
        public static IReadOnlyList<MailboxVerdict> Judge(
            IReadOnlyList<MailboxToJudge> mailboxes, IndexFolderCounts index, WindowsSearchCondition windows, Func<string, long, long, TimeSpan> stoodFor)
        {
            if (mailboxes == null)
            {
                throw new ArgumentNullException(nameof(mailboxes));
            }

            if (index == null)
            {
                throw new ArgumentNullException(nameof(index));
            }

            if (stoodFor == null)
            {
                throw new ArgumentNullException(nameof(stoodFor));
            }

            // How long the numbers stood goes by what the index itself holds, so that a search and outlook_health, which
            // reads no new mail, watch the same two numbers.
            FolderVerdict Compare(
                string key, string path, string indexPath, IReadOnlyDictionary<string, MailboxToJudge> folders, long? inOutlook, long held, long? foundWithNewMail,
                bool readWhole, bool cut)
            {
                // Of two folders the index files as one, a look at the one has other numbers than a look at both. With one clock for
                // the two, a search of the mailbox and a repair of the folder would each start it again, and neither would see it run.
                string clock = key + "\0" + string.Join("\0", folders.Keys.OrderBy(id => id, StringComparer.OrdinalIgnoreCase));
                TimeSpan stood = inOutlook.HasValue ? stoodFor(clock, inOutlook.Value, held) : TimeSpan.Zero;

                // Where the index holds every mail by itself, what the check read adds nothing: a mail that came in after the
                // check was read has been taken in meanwhile.
                bool withNewMail = foundWithNewMail != null && (readWhole || held != inOutlook);
                long found = withNewMail ? foundWithNewMail!.Value : held;
                SearchVerdict verdict = cut ? SearchVerdict.CannotJudge : Judge(inOutlook, found, windows, stood);
                return new FolderVerdict(path, folders, inOutlook, found, verdict, stood, indexPath, held, readWhole, withNewMail);
            }

            // What the index files as one folder is compared as one folder, whichever Outlook folders are behind it.
            var sums = new Dictionary<string, IndexedFolder>(StringComparer.OrdinalIgnoreCase);
            foreach (MailboxToJudge mailbox in mailboxes)
            {
                foreach (OutlookFolderCount folder in mailbox.Folders)
                {
                    string key = KeyOf(mailbox, mailbox.IndexPathOf(folder));
                    if (!sums.TryGetValue(key, out IndexedFolder? sum))
                    {
                        sums[key] = sum = new IndexedFolder();
                    }

                    sum.Add(folder, mailbox);
                }
            }

            List<MailboxVerdict> verdicts = new List<MailboxVerdict>(mailboxes.Count);
            foreach (MailboxToJudge mailbox in mailboxes)
            {
                IReadOnlyDictionary<string, long> held = mailbox.IndexStore == null
                    ? new Dictionary<string, long>()
                    : index.Of(mailbox.IndexStore);
                bool cut = mailbox.IndexStore != null && index.IsCut(mailbox.IndexStore);
                List<FolderVerdict> folders = new List<FolderVerdict>();
                List<FolderVerdict> setAside = new List<FolderVerdict>();
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (OutlookFolderCount folder in mailbox.Folders)
                {
                    string indexPath = mailbox.IndexPathOf(folder);
                    string key = KeyOf(mailbox, indexPath);
                    if (!seen.Add(key))
                    {
                        continue;
                    }

                    IndexedFolder sum = sums[key];
                    if (!sum.HoldsMail)
                    {
                        continue;
                    }

                    held.TryGetValue(indexPath, out long inIndex);
                    (sum.IsSetAside ? setAside : folders)
                        .Add(Compare(key, folder.Path, indexPath, sum.MailboxOf, sum.Items, inIndex, sum.FoundWithNewMail, sum.ReadWhole, cut));
                }

                if (mailbox.WholeMailbox)
                {
                    foreach (KeyValuePair<string, long> gone in held.OrderBy(f => f.Key, StringComparer.OrdinalIgnoreCase))
                    {
                        if (BelongsTo(mailbox, gone.Key) && !IsTheTopOf(mailbox, gone.Key) && !mailbox.LeavesOut(gone.Key) && !sums.ContainsKey(KeyOf(mailbox, gone.Key)))
                        {
                            folders.Add(Compare(KeyOf(mailbox, gone.Key), gone.Key, gone.Key, new Dictionary<string, MailboxToJudge>(), 0, gone.Value, null, false, cut));
                        }
                    }
                }

                SearchVerdict verdict = mailbox.Obstacles.Count > 0
                    ? SearchVerdict.CannotJudge
                    : folders.Count == 0 ? SearchVerdict.Complete : folders.Max(f => f.Verdict);
                verdicts.Add(new MailboxVerdict(mailbox, verdict, folders, setAside));
            }

            return verdicts;
        }

        /// <summary>
        /// One folder's verdict from its two numbers, what Windows Search is doing, and how long the two have stood apart
        /// while it was idle: until <see cref="DifferenceWatch.AnnouncementTime"/> has passed it may not have heard of
        /// the change, so an idle Windows Search is not yet a finished one. What the index holds too much of says nothing
        /// about Windows Search: such an entry can stay for weeks. While Windows Search stands still, or does not say what
        /// it does, no two numbers say anything.
        /// </summary>
        public static SearchVerdict Judge(long? inOutlook, long inIndex, WindowsSearchCondition windows, TimeSpan stood)
        {
            if (inOutlook == null)
            {
                return SearchVerdict.CannotJudge;
            }

            if (inOutlook.Value == 0)
            {
                return SearchVerdict.Complete;
            }

            if (windows == WindowsSearchCondition.NoAnswer)
            {
                return SearchVerdict.NoAnswer;
            }

            if (windows == WindowsSearchCondition.Stopped || windows == WindowsSearchCondition.Stuck)
            {
                return SearchVerdict.Stopped;
            }

            if (inOutlook.Value == inIndex)
            {
                return SearchVerdict.Complete;
            }

            if (inIndex > inOutlook.Value)
            {
                return SearchVerdict.MoreInIndex;
            }

            return windows == WindowsSearchCondition.Working || stood < DifferenceWatch.AnnouncementTime
                ? SearchVerdict.Behind
                : SearchVerdict.UnreadableMails;
        }

        /// <summary>
        /// Whether an index folder no Outlook folder answers to is this mailbox's: below its own name for a shared
        /// mailbox, and for an account everything but what stands below the shared mailboxes it opened.
        /// </summary>
        internal static bool BelongsTo(MailboxToJudge mailbox, string indexPath)
        {
            return mailbox.FiledAs != null ? IsBelow(indexPath, mailbox.FiledAs) : !mailbox.SharedMailboxes.Any(shared => IsBelow(indexPath, shared));
        }

        /// <summary>
        /// Whether this is the mailbox itself, which is no folder that can be gone. The index keeps blank entries there for a shared
        /// mailbox, without subject, sender or time, about one for each of its folders (58 beside 57 folders, 60 beside 59).
        /// </summary>
        private static bool IsTheTopOf(MailboxToJudge mailbox, string indexPath)
        {
            return string.Equals(indexPath, mailbox.FiledAs ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsBelow(string path, string top)
        {
            return path.StartsWith(top + "/", StringComparison.OrdinalIgnoreCase) || string.Equals(path, top, StringComparison.OrdinalIgnoreCase);
        }

        private static string KeyOf(MailboxToJudge mailbox, string indexPath)
        {
            // A mailbox tied to no index store shares its folders with nobody: its own name keeps them apart.
            return (mailbox.IndexStore?.StorePrefix ?? "\0" + (mailbox.StoreId ?? mailbox.Name)) + "\0" + indexPath;
        }

        private sealed class IndexedFolder
        {
            private readonly Dictionary<string, MailboxToJudge> _mailboxOf = new Dictionary<string, MailboxToJudge>(StringComparer.OrdinalIgnoreCase);

            internal long? Items { get; private set; } = 0;

            internal long? FoundWithNewMail { get; private set; }

            /// <summary>Whether any of the folders behind it is for mail and compared.</summary>
            internal bool HoldsMail { get; private set; }

            /// <summary>Whether all of them were read whole from Outlook.</summary>
            internal bool ReadWhole { get; private set; } = true;

            /// <summary>Whether all of them are <see cref="NotSearchableFolder"/> or stand in it.</summary>
            internal bool IsSetAside { get; private set; } = true;

            /// <summary>The folders behind it, by their ids, with the mailbox each stands in: two shared mailboxes of one name have one place.</summary>
            internal IReadOnlyDictionary<string, MailboxToJudge> MailboxOf => _mailboxOf;

            internal void Add(OutlookFolderCount folder, MailboxToJudge mailbox)
            {
                if (folder.IsOutbox)
                {
                    return;
                }

                Items = Items.HasValue && folder.Items.HasValue ? Items.Value + folder.Items.Value : (long?)null;

                // Of folders that were read whole each has a number of its own. Any other's is that of all the index files as one.
                FoundWithNewMail = folder.ReadWhole && FoundWithNewMail != null
                    ? FoundWithNewMail + folder.FoundWithNewMail
                    : FoundWithNewMail ?? folder.FoundWithNewMail;
                HoldsMail |= folder.IsMailFolder;
                ReadWhole &= folder.ReadWhole;
                IsSetAside &= NotSearchableFolder.Holds(folder.Path, folder.Name);
                if (folder.EntryId != null)
                {
                    _mailboxOf[folder.EntryId] = mailbox;
                }
            }
        }
    }
}
