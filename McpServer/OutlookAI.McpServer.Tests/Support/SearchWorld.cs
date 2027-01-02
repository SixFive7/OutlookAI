// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using OutlookAI.McpServer.Tests.T1;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A made-up profile for a search from end to end. What Outlook holds and what the Windows index holds are two lists per
/// folder, which a test fills and changes apart from each other, also between two steps of one search (<see cref="Before"/>).
/// The service under it is the product's own.
/// <para>
/// The index answers the statements the product writes: the store list, the count per folder, one folder's rows, the newest mail
/// and the search. A mail is a match when its subject or its whole text holds <see cref="Word"/>, or when the search asks for
/// no words; a search for a conversation finds the mails with its ID.
/// </para>
/// </summary>
internal sealed class SearchWorld
{
    /// <summary>What every search here looks for.</summary>
    internal const string Word = "invoice";

    /// <summary>When the scene starts. <see cref="Now"/> moves; the mail in it does not.</summary>
    internal static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);

    private static readonly Regex Paths = new("System\\.ItemFolderPathDisplay='((?:[^']|'')*)'", RegexOptions.CultureInvariant);
    private static readonly Regex Conversations = new("System\\.Message\\.ConversationID='([^']*)'", RegexOptions.CultureInvariant);

    /// <summary>The folders Outlook leaves out of a conversation, and the Outbox, whose mail the session does not open.</summary>
    private static readonly string[] OutsideAConversation = { "Deleted Items", "Drafts", "Outbox" };

    private static readonly Regex Addresses = new("System\\.ItemUrl='([^']*)'", RegexOptions.CultureInvariant);
    private static readonly Regex Limits = new("System\\.Message\\.DateReceived (>=|<) '([^']*)'", RegexOptions.CultureInvariant);

    /// <summary>Two limits in brackets of their own: one of the times a part of a folder is asked for by.</summary>
    private static readonly Regex SomeTimes = new(@"\(System\.Message\.DateReceived >= '[^']*' AND System\.Message\.DateReceived < '[^']*'\)", RegexOptions.CultureInvariant);

    private readonly List<Mailbox> _mailboxes = new();
    private readonly List<Mailbox> _onlyInTheIndex = new();
    private readonly List<Mailbox> _imap = new();
    private int _mode;
    private int _ids;

    /// <summary>
    /// One mail. <see cref="Cut"/>: the check of new mail gets only a part of its text, <see cref="Body"/>, and
    /// <see cref="Whole"/> is all of it. <see cref="Fields"/>: what the check gets of the people, the categories and the names of
    /// attachments, and <see cref="WholeFields"/> what a draft that is opened gives of them; null when that is all of it and says
    /// nothing. <see cref="ReceivedUtc"/> of a draft is when it was made. <see cref="NoMail"/>: an item of another kind
    /// that comes with mail, such as a bounce. <see cref="NoTime"/>: neither Outlook nor the index says when it came in, and
    /// <see cref="ReceivedUtc"/> is then its last change alone.
    /// </summary>
    internal sealed record Mail(
        string EntryId, string Subject, DateTime ReceivedUtc, long Size, string? Body, bool Cut, bool HasAttachments, ComSearchFields? Fields = null,
        string? Whole = null, ComSearchFields? WholeFields = null, string? Conversation = null, bool NoMail = false, bool NoTime = false, DateTime? ChangedUtc = null,
        bool HeaderOnly = false)
    {
        /// <summary>When it last changed: when it came in, unless it was edited.</summary>
        internal DateTime LastChange => ChangedUtc ?? ReceivedUtc;

        /// <summary>When it came in, as Outlook and the index say it.</summary>
        internal DateTime? CameInUtc => NoTime ? null : ReceivedUtc;
    }

    /// <summary>The text of an attachment, which only the index has.</summary>
    internal sealed record AttachmentText(Mail Of, string FileName, string? Kind);

    /// <summary>One folder, by what Outlook holds of it and what the index does.</summary>
    internal sealed class Folder
    {
        internal Folder(Mailbox mailbox, string path, bool forMail, string[]? names = null)
        {
            Mailbox = mailbox;
            Path = path;
            ForMail = forMail;
            Names = names ?? path.Split('/');
            Name = Names[^1];
            EntryId = names != null ? TestFolders.FolderEntryIdOfNames(mailbox.Key, names) : mailbox.SharedUnder == null ? TestFolders.FolderEntryId(mailbox.Key, path) : TestFolders.SharedFolderEntryId(mailbox.Key, path, asOutlookGivesIt: false);
            FromOutlook = mailbox.SharedUnder == null ? EntryId : TestFolders.SharedFolderEntryId(mailbox.Key, path, asOutlookGivesIt: true);
        }

        internal Mailbox Mailbox { get; }

        internal string Path { get; }

        internal string Name { get; }

        /// <summary>Its names from the top of the mailbox down.</summary>
        internal IReadOnlyList<string> Names { get; }

        internal bool ForMail { get; }

        /// <summary>Its entry id in the form that lasts, as a mailbox's own table gives it.</summary>
        internal string EntryId { get; }

        /// <summary>Its entry id as Outlook gives it, folder by folder and with a mail: another form in a shared mailbox.</summary>
        internal string FromOutlook { get; }

        internal string Id => OutlookIds.FolderIdFromEntryId(EntryId)!;

        /// <summary>Whether Outlook opens this folder by that entry id: it takes either form.</summary>
        internal bool OpensBy(string? entryId) => OutlookIds.OneFolder.Equals(EntryId, entryId);

        /// <summary>The walk that reads new mail does not know where this folder stands.</summary>
        internal bool PathUnknown { get; set; }

        /// <summary>The names Outlook gives of the way down to this folder, where it does not give them all; null when it does.</summary>
        internal string[]? NamesGiven { get; set; }

        /// <summary>Outlook counts it and does not give its mails to the check of new mail.</summary>
        internal bool NotGiven { get; set; }

        /// <summary>Outlook lists it and does not open it.</summary>
        internal bool DoesNotOpen { get; set; }

        /// <summary>Outlook does not say how many items it holds.</summary>
        internal bool CountNotGiven { get; set; }

        /// <summary>How many items Outlook counts here that its list of the folder does not show.</summary>
        internal int CountedAndNotListed { get; set; }

        /// <summary>False for a folder only the index still knows.</summary>
        internal bool OutlookHasIt { get; set; } = true;

        /// <summary>One of the folders in which Outlook keeps its sync logs and conflict copies, as it says itself, whatever the name.</summary>
        internal bool IsSyncIssues { get; init; }

        /// <summary>Whether mail stands here that is still to be sent, as Outlook says; null when it does not say.</summary>
        internal bool? HoldsMailToSend { get; set; } = false;

        internal List<Mail> InOutlook { get; } = new();

        internal List<Mail> InIndex { get; } = new();

        internal List<AttachmentText> AttachmentsInIndex { get; } = new();

        /// <summary>The folder's path below the index store: a shared mailbox is filed under an account, without its own nesting.</summary>
        internal string IndexPath => Mailbox.SharedUnder == null ? Path : Mailbox.Name + "/" + Name;

        /// <summary>How the index writes the folder in the addresses of its mails, where that is not its path.</summary>
        internal string? Address { get; set; }
    }

    /// <summary>One mailbox of the profile, with its place in the index; <see cref="IndexPrefix"/> is null where it has none.</summary>
    internal sealed class Mailbox
    {
        internal Mailbox(ComStoreDetail detail, string? indexPrefix, string indexName, Mailbox? sharedUnder, string? key = null)
        {
            Key = key ?? detail.DisplayName;
            Detail = detail;
            IndexPrefix = indexPrefix;
            IndexName = indexName;
            SharedUnder = sharedUnder;
        }

        internal ComStoreDetail Detail { get; }

        internal string Name => Detail.DisplayName;

        /// <summary>What its ids and its folders' are drawn from: its name, unless another mailbox has that name too.</summary>
        internal string Key { get; }

        internal string StoreEntryId => Detail.StoreId;

        internal string Id => TestFolders.StoreId(Key);

        /// <summary>Where a data file stands, by which it is found in the index.</summary>
        internal string? File { get; init; }

        internal string? IndexPrefix { get; set; }

        internal string IndexName { get; }

        internal Mailbox? SharedUnder { get; }

        internal List<Folder> Folders { get; } = new();

        internal Folder this[string path] => Folders.Single(f => f.Path == path);

        /// <summary>
        /// A folder with so many mails, all of them in the index too, from a day before the scene and further back. It has
        /// <paramref name="names"/>, from the top down, where the path does not say them: a name can hold a '/'.
        /// </summary>
        internal Folder Holding(SearchWorld world, string path, int mails, bool forMail = true, bool isSyncIssues = false, string[]? names = null)
        {
            Folder folder = new(this, path, forMail, names)
            {
                IsSyncIssues = isSyncIssues,
                Address = names == null ? null : string.Join("/", (SharedUnder == null ? names : new[] { Name, names[^1] }).Select(MapiUrlSegment.Encode)),
            };
            Folders.Add(folder);
            for (int i = 0; i < mails; i++)
            {
                world.Index(folder, world.Put(folder, "Old mail " + i.ToString(CultureInfo.InvariantCulture), Noon.AddDays(-1).AddHours(-i)));
            }

            return folder;
        }
    }

    /// <summary>The clock the search check measures on.</summary>
    internal DateTime Now { get; set; } = Noon;

    /// <summary>
    /// What happens while a search waits for something that comes by itself, after which it looks again. <see cref="Now"/> has moved by the pause
    /// then. Null: nobody waits any more, as in a server that is closing, so that a refusal is seen at its first look.
    /// </summary>
    internal Action? DuringAPause { get; set; }

    /// <summary>How many seconds the searches waited, pause by pause.</summary>
    internal List<double> Pauses { get; } = new();

    /// <summary>Whether the index has a row for every folder itself, by which a folder of a data file is found without Outlook.</summary>
    internal bool FoldersHaveRows { get; set; }

    /// <summary>What Windows Search says of itself.</summary>
    internal WindowsSearchReading Windows { get; set; } = Idle();

    /// <summary>Whether Windows Search is set to take a place in.</summary>
    internal Func<string, bool?> InWindowsSearchScope { get; set; } = _ => true;

    internal ComConnectionModes? Connection { get; set; }

    internal MailboxOfflinePeriods? Periods { get; set; }

    /// <summary>What was noted of those periods.</summary>
    internal OfflinePeriodNotesInMemory PeriodNotes { get; } = new();

    /// <summary>When the data file at this path was made, which Windows says; an account's is a year old unless a test makes it new.</summary>
    internal Func<string, DateTime> DataFileMade { get; set; } = _ => Noon.AddYears(-1);

    /// <summary>The Outlooks that run; <see cref="RestartOutlook"/> puts a new one there.</summary>
    internal List<ProcessStamp> Outlooks { get; } = new() { new ProcessStamp(4242, Noon.AddHours(-8).Ticks) };

    /// <summary>The name of the profile that Outlook runs with; null when Outlook does not say it.</summary>
    internal string? RunsWithProfile { get; set; } = "Work";

    /// <summary>
    /// Called before every step with its name and how often it was taken: <c>sweep</c> (new mail read from Outlook),
    /// <c>folders</c> (a mailbox's folders counted in Outlook), <c>places</c> (the index's list of the mailboxes it holds),
    /// <c>count</c> (the index counted per folder), <c>older</c> (the same, of the mail before or after a moment),
    /// <c>search</c>, <c>mails</c> and <c>entries</c> (one folder read mail by mail, from Outlook and from the index),
    /// <c>open</c> (some drafts opened), <c>conversation</c> (a mail's conversation read by Outlook), <c>find</c> (the mail of
    /// a hit looked for), <c>describe</c> (a folder opened to see where it stands), <c>make</c> (a folder made) and <c>move</c> (one
    /// mail moved).
    /// </summary>
    internal Action<string, int>? Before { get; set; }

    /// <summary>Outlook does not run and does not start.</summary>
    internal bool OutlookIsGone { get; set; }

    /// <summary>What comes when Outlook is asked which folder an ID names; null when it says so.</summary>
    internal Exception? NoWordOnAFolder { get; set; }

    /// <summary>Why Outlook makes no folder, in the words of the session; null when it does.</summary>
    internal string? FolderRefused { get; set; }

    /// <summary>Why Outlook does not move a mail, in the words of the session; null when it does. It can throw, as the session does.</summary>
    internal Func<Mail, string?> MoveRefused { get; set; } = _ => null;

    /// <summary>One mail as Outlook opens it in the mailbox with this StoreID, for a test that reads one.</summary>
    internal Func<Mail, string?, ComItemDetail>? ReadAs { get; set; }

    /// <summary>Whether Outlook's list of the Outbox and of Drafts gives no conversation ID; nothing promises that it does.</summary>
    internal bool ListsGiveNoConversationId { get; set; }

    /// <summary>The mails Outlook's own conversation lacks, though they stand in the mailbox.</summary>
    internal HashSet<Mail> MissingFromConversations { get; } = new();

    /// <summary>What Outlook's own conversation says of itself (<see cref="ComConversation.NotWhole"/>).</summary>
    internal string? ConversationNotWhole { get; set; }

    /// <summary>The Windows Search service, for the repair that restarts it.</summary>
    internal WindowsSearchServiceInMemory WindowsSearchService { get; } = new();

    /// <summary>Whether that service is disabled; null when Windows does not say.</summary>
    internal bool? WindowsSearchIsDisabled { get; set; } = false;

    /// <summary>The addresses Windows Search was asked to read again, in that order (<see cref="AddressOf"/>).</summary>
    internal List<string> ReadAgain { get; } = new();

    /// <summary>Whether it takes such a question.</summary>
    internal bool TakesReadAgain { get; set; } = true;

    /// <summary>The address by which Windows Search is asked for a mail that stands in this folder.</summary>
    internal static string AddressOf(Folder folder, Mail mail) =>
        EntryIdCodec.TryEncodeMessageEntryId(mail.EntryId, out string? tail) ? Entries.UrlOf(folder) + "/" + tail : throw new ArgumentException("no id of a data file", nameof(mail));

    /// <summary>How many seconds the index had for each whole list of a folder it was asked for.</summary>
    internal List<int?> SecondsForAFolder { get; } = new();

    /// <summary>The Outlook profile, for the repair that sets an account's offline period.</summary>
    internal FakeProfile Profile { get; } = new("Work");

    /// <summary>The way to Outlook of the last <see cref="Service"/>, which tells how much time each call was given.</summary>
    internal DirectGateway? Gateway { get; private set; }

    /// <summary>How often each step was taken.</summary>
    internal Dictionary<string, int> Steps { get; } = new();

    /// <summary>The mailboxes and folders Outlook was asked to count, in order: "name", or "name:folder".</summary>
    internal List<string> Counted { get; } = new();

    /// <summary>
    /// What the servers of Exchange mailboxes hold, by the mailbox's name: a number for each folder path. One that is not named here
    /// gives no answer, and a folder with <see cref="NotSaid"/> has an answer without its number.
    /// </summary>
    internal Dictionary<string, Dictionary<string, long>> Servers { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The mailboxes whose folders do not come in one table, so that Outlook is asked folder by folder.</summary>
    internal Func<Mailbox, bool> GivesNoTable { get; set; } = _ => false;

    /// <summary>How often tables were asked for, of however many mailboxes together.</summary>
    internal int TablesAsked { get; private set; }

    /// <summary>The mailboxes a table was asked for, and whether only the copy on this PC was to be read.</summary>
    internal List<(string Mailbox, bool OnlyTheCopyHere)> AskedForItsTable { get; } = new();

    /// <summary>How often the servers were asked.</summary>
    internal int ServersAsked { get; private set; }

    /// <summary>The drafts that were opened, by their subject.</summary>
    internal List<string> Opened { get; } = new();

    /// <summary>The search statements, as they were sent.</summary>
    internal List<string> Searched { get; } = new();

    /// <summary>Every sweep Outlook was asked for: the one mailbox, the start for a mailbox without its own, and the mailboxes' own.</summary>
    internal List<(string? OnlyStore, DateTime SinceUtc, IReadOnlyDictionary<string, DateTime>? PerStore)> Swept { get; } = new();

    /// <summary>The mailboxes in which those sweeps read a folder.</summary>
    internal HashSet<string> SweptMailboxes { get; } = new();

    internal static WindowsSearchReading Idle() => new() { Status = 0, ItemsInIndex = 100 };

    internal static WindowsSearchReading Working(long waiting = 1350) =>
        new() { Status = 5, Waiting = waiting, ItemsInIndex = 100 };

    internal int Times(string step) => Steps.GetValueOrDefault(step);

    // ------------------------------------------------------------------ the profile

    /// <summary>
    /// A data file, tied to its place in the index by its own name and by the hash of its path. <paramref name="ownName"/> is
    /// that name where the profile calls it by another. With <paramref name="at"/> it stands at that path and has ids of its own,
    /// so that two can have one name.
    /// </summary>
    internal Mailbox DataFile(string name, bool indexed = true, string? indexedFrom = null, string? ownName = null, string? at = null, int? position = null)
    {
        string file = at ?? FileOf(name);
        string key = at == null ? name : name + "|" + at;
        ownName ??= name;
        return Add(new Mailbox(
            new ComStoreDetail(
                name, Convert.ToHexString(TestFolders.PstStoreEntryId(file)), 3, false, ownName: ownName, profilePosition: position,
                rootFolderEntryId: TestFolders.RootEntryId(key)),
            indexed ? PlaceOf(ownName, indexedFrom ?? file) : null, ownName, null, key)
        {
            File = file,
        });
    }

    private static string FileOf(string name) => @"C:\Data\" + name + ".pst";

    /// <summary>Where the index files a data file that stands at this path.</summary>
    private static string PlaceOf(string name, string file) => IndexSearchService.CurrentUserMapiRoot() + name + "($"
        + StoreHash.Compute(TestFolders.PstStoreEntryId(file)).ToString("x", CultureInfo.InvariantCulture) + ")";

    /// <summary>Windows Search takes in a data file it did not know, whole.</summary>
    internal static void TakeIn(Mailbox dataFile) => dataFile.IndexPrefix = PlaceOf(dataFile.IndexName, dataFile.File!);

    /// <summary>The user closes a mailbox in Outlook. The index keeps what it holds of it.</summary>
    internal void Close(Mailbox mailbox)
    {
        _mailboxes.Remove(mailbox);
        _onlyInTheIndex.Add(mailbox);
    }

    /// <summary>
    /// An Exchange account's mailbox, kept whole on this PC and tied to its place in the index by its name and by this hash.
    /// Another <paramref name="signature"/> than the hash is made of, or an empty one, which is one that does not read, leaves
    /// that place somebody else's.
    /// </summary>
    internal Mailbox Account(string address, string storeEntryId, string hash, string? signature = null)
    {
        signature ??= SignatureOf(hash);
        Mailbox account = Add(new Mailbox(
            new ComStoreDetail(address, storeEntryId, 0, true, filePath: @"C:\Data\" + address + ".ost", mappingSignatureHex: signature), IndexSearchService.CurrentUserMapiRoot() + address + "($" + hash + ")", address, null));
        Periods = new MailboxOfflinePeriods(Array.Empty<ProfileRegistryEntry>(), 0, 0, false);
        Connect(700);
        return account;
    }

    /// <summary>The mapping signature of which the index makes this hash: one of four bytes is its own hash.</summary>
    internal static string SignatureOf(string hash) =>
        Convert.ToHexString(BitConverter.GetBytes(uint.Parse(hash, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture)));

    /// <summary>The mailbox of an IMAP account. Outlook says of its store what it says of a data file, and only the account's type tells them apart.</summary>
    internal Mailbox Imap(string address)
    {
        Mailbox mailbox = DataFile(address);
        _imap.Add(mailbox);
        Connect(_mode);
        return mailbox;
    }

    /// <summary>Outlook says this of its connection (OlExchangeConnectionMode) for every Exchange account there is now.</summary>
    internal void Connect(int mode)
    {
        _mode = mode;
        Connection = new ComConnectionModes(
            mode,
            _mailboxes.Where(m => m.Detail.ExchangeStoreType == StoreTypes.OwnMailbox).Select(m => new ComAccountConnection(m.Name, m.StoreEntryId, mode))
                .Concat(_imap.Select(m => new ComAccountConnection(m.Name, m.StoreEntryId, 0, accountType: 1)))
                .ToList());
    }

    /// <summary>
    /// A shared mailbox, which Outlook keeps in the account that opened it and the index files below that account. With a
    /// <paramref name="key"/> it has ids of its own, so that two can have one name.
    /// </summary>
    internal Mailbox Shared(string name, string storeEntryId, Mailbox account, string? key = null)
    {
        return Add(new Mailbox(
            new ComStoreDetail(name, storeEntryId, 1, false, filePath: account.Detail.FilePath, rootFolderEntryId: key == null ? null : TestFolders.RootEntryId(key)),
            account.IndexPrefix, account.IndexName, account, key));
    }

    /// <summary>The place the index has for a shared mailbox below a second account that opened it. Outlook lists the mailbox once.</summary>
    internal Mailbox AlsoBelow(Mailbox account, Mailbox shared)
    {
        Mailbox there = new(shared.Detail, account.IndexPrefix, account.IndexName, account, shared.Key);
        _onlyInTheIndex.Add(there);
        return there;
    }

    /// <summary>An organization's public folders, which Outlook lists among the mailboxes.</summary>
    internal Mailbox PublicFolders(string name, string storeEntryId) => Add(new Mailbox(new ComStoreDetail(name, storeEntryId, 2, false), null, name, null));

    /// <summary>A mailbox Outlook lists at this place and does not open.</summary>
    internal Mailbox Unopened(int position, string failure)
    {
        ComStoreDetail detail = OutlookComSession.UnopenedStoreDetail(position, failure);
        return Add(new Mailbox(detail, null, detail.DisplayName, null));
    }

    /// <summary>Any other mailbox, as the test describes it.</summary>
    internal Mailbox Add(Mailbox mailbox)
    {
        _mailboxes.Add(mailbox);
        return mailbox;
    }

    /// <summary>
    /// A second place in the index of this mailbox's name, which no open mailbox is tied to: what Windows Search keeps after a
    /// data file was moved or made anew, or another profile's of that name. It can bear another name than the mailbox's own.
    /// </summary>
    internal Mailbox OldCopy(Mailbox of, string hash, string? name = null)
    {
        name ??= of.IndexName;
        Mailbox copy = new(of.Detail, IndexSearchService.CurrentUserMapiRoot() + name + "($" + hash + ")", name, null);
        _onlyInTheIndex.Add(copy);
        return copy;
    }

    /// <summary>
    /// One mailbox is an account of its own and, listed first and by another name, a shared mailbox of another account. Outlook gives
    /// both entries one StoreID and one top folder.
    /// </summary>
    internal static SearchWorld ListedTwice(out Mailbox own, out Mailbox view)
    {
        SearchWorld world = new();
        string top = TestFolders.RootEntryId("info@example.com");
        Mailbox account = world.Account("alice@example.com", "AA10", "1a2b");
        account.Holding(world, "Inbox", 3);
        view = world.Add(new Mailbox(new ComStoreDetail("Info", "AA80", 1, false, rootFolderEntryId: top), account.IndexPrefix, account.IndexName, account));
        own = world.Add(new Mailbox(
            new ComStoreDetail("info@example.com", "AA80", 4, true, mappingSignatureHex: SignatureOf("3c4d"), rootFolderEntryId: top),
            OutlookAI.Core.IndexSearch.IndexSearchService.CurrentUserMapiRoot() + "info@example.com($3c4d)", "info@example.com", null));
        return world;
    }

    /// <summary>One data file with an Inbox of <paramref name="mails"/>.</summary>
    internal static SearchWorld OneDataFile(out Folder inbox, int mails = 5)
    {
        SearchWorld world = new();
        inbox = world.DataFile("alice@example.com").Holding(world, "Inbox", mails);
        return world;
    }

    // ------------------------------------------------------------------ what happens in it

    /// <summary>A mail in Outlook and not in the index.</summary>
    internal Mail Put(
        Folder folder, string subject, DateTime? receivedUtc = null, string? body = "text", bool cut = false, bool attachments = false, long size = 1000,
        ComSearchFields? fields = null, string? whole = null, ComSearchFields? wholeFields = null, string? conversation = null,
        bool noMail = false, bool noTime = false)
    {
        Mail mail = new(
            NewEntryId(folder), subject, receivedUtc ?? Noon, size, body, cut || whole != null, attachments, fields, whole, wholeFields, conversation, noMail, noTime);
        folder.InOutlook.Add(mail);
        return mail;
    }

    /// <summary>A mail in Outlook gets another text. The index keeps what it holds of it.</summary>
    internal static Mail Edit(Folder folder, Mail mail, string whole, DateTime changedUtc)
    {
        Mail edited = mail with { ChangedUtc = changedUtc, Cut = true, Whole = whole };
        folder.InOutlook[folder.InOutlook.IndexOf(mail)] = edited;
        return edited;
    }

    /// <summary>Windows Search takes a mail in.</summary>
    internal void Index(Folder folder, Mail mail) => folder.InIndex.Add(mail);

    /// <summary>A mail in both.</summary>
    internal Mail PutIndexed(Folder folder, string subject, DateTime? receivedUtc = null, long size = 1000, string? conversation = null)
    {
        Mail mail = Put(folder, subject, receivedUtc, size: size, conversation: conversation);
        Index(folder, mail);
        return mail;
    }

    /// <summary>An entry of a mail that is gone from Outlook.</summary>
    internal Mail Leftover(Folder folder, string subject, DateTime? receivedUtc = null, string? conversation = null)
    {
        Mail mail = new(NewEntryId(folder), subject, receivedUtc ?? Noon.AddDays(-30), 1000, null, false, false, Conversation: conversation);
        Index(folder, mail);
        return mail;
    }

    /// <summary>The user closes Outlook and starts it again, now.</summary>
    internal void RestartOutlook()
    {
        int next = Outlooks.Select(o => o.Pid).DefaultIfEmpty(0).Max() + 1;
        Outlooks.Clear();
        Outlooks.Add(new ProcessStamp(next, Now.Ticks));
    }

    private string NewEntryId(Folder folder)
    {
        byte[] id = new byte[24];
        Array.Copy(TestFolders.Uid(folder.Mailbox.Key), 0, id, 4, 16);
        BitConverter.GetBytes((++_ids << 5) | 4).CopyTo(id, 20);
        return Convert.ToHexString(id);
    }

    // ------------------------------------------------------------------ the search

    /// <summary>The product over this profile: a server that has just started, with nothing remembered.</summary>
    internal MailService Service(ILeftOutMailboxes? leftOut = null)
    {
        Gateway = new DirectGateway(Session());
        MailService service = new(Gateway, null, new Entries(this))
        {
            WindowsSearch = new Indexer(this),
            ReadOfflinePeriods = _ => Periods,
            PeriodHistory = () => new OfflinePeriodHistory(PeriodNotes, () => Outlooks.ToList(), Now, file => DataFileMade(file)),
            SearchCheckClock = () => Now,
            Pause = pause =>
            {
                if (DuringAPause == null)
                {
                    return false;
                }

                Pauses.Add(pause.TotalSeconds);
                Now += pause;
                DuringAPause();
                return true;
            },
        };
        service.LeftOut = leftOut ?? new LeftOutInMemory();

        // A repair reaches this scene and never the PC: no registry, no service, no prompt.
        service.SearchFixes = service.SearchFixes.Select(fix => fix.Name switch
        {
            SearchFixNames.RestartWindowsSearch => new RestartWindowsSearch(service, WindowsSearchService),
            SearchFixNames.KeepAllMail => new KeepAllMail(service, Profile.Registry),
            _ => fix,
        }).ToList();
        return service;
    }

    /// <summary>A search for <see cref="Word"/>.</summary>
    internal static SearchRequest Request(string? storeId = null, string? folderId = null, int top = 25) =>
        new() { Query = Word, StoreId = storeId, FolderId = folderId, Top = top };

    /// <summary>The refusal of a search that has to refuse, with its text.</summary>
    internal static SearchRefusedException Refused(MailService service, SearchRequest? request = null) =>
        Xunit.Assert.Throws<SearchRefusedException>(() => service.Search(request ?? Request()));

    /// <summary>
    /// What a search waits for before it refuses with this: "a change", "a look of 10 s", "130 s to read again", "3 to take in", one after the other for
    /// several mailboxes. "nothing, and time helps" where nobody knows how long it takes, and "nothing" where time does not help.
    /// </summary>
    internal static string WaitsFor(SearchRefusal refusal) => refusal.Waits.Count == 0
        ? (refusal.TimeHelps ? "nothing, and time helps" : "nothing")
        : string.Join(", ", refusal.Waits.Select(w => w.Look != null ? $"a look of {w.Look.Seconds} s"
            : w.ReadAgain != null ? $"{w.ReadAgain.Value.TotalSeconds} s to read again"
            : w.ToTakeIn != null ? $"{w.ToTakeIn} to take in"
            : "a change"));

    /// <summary>
    /// Goes through what it takes until a mail that stays out of the index is called unreadable: the difference stands, Windows Search
    /// is asked to read the mail again, and the time it has for that goes by. The search after this one says so.
    /// </summary>
    internal void StaysOut(MailService service, SearchRequest? request = null)
    {
        Refused(service, request);
        Now += DifferenceWatch.AnnouncementTime;
        Refused(service, request);
        Now += MailsReadAgain.Time;
    }

    /// <summary>Time goes by in which this server looks at Windows Search every few minutes, as it does while searches are asked for.</summary>
    internal void GoesBy(MailService service, TimeSpan time)
    {
        for (DateTime end = Now + time; Now < end;)
        {
            Now = end - Now > DifferenceWatch.NobodyLooked ? Now + DifferenceWatch.NobodyLooked : end;
            if (Now < end)
            {
                service.LookAtWindowsSearch();
            }
        }
    }

    /// <summary>The subjects of an answer, in its order.</summary>
    internal static IEnumerable<string?> Subjects(SearchOutcome answer) => answer.Hits.Select(h => h.Subject);

    private void Step(string name)
    {
        int nth = Steps[name] = Times(name) + 1;
        Before?.Invoke(name, nth);
    }

    // ------------------------------------------------------------------ Outlook

    private IOutlookSession Session()
    {
        return StandInSession.Create(_mailboxes.Select(m => m.Detail).ToList(), s =>
        {
            s.Answering(nameof(IOutlookSession.GetStoreDetails), _ => OutlookIsGone
                ? throw new OutlookUnavailableException("Outlook is not running and could not be started.")
                : TestFolders.WithRoots(_mailboxes.Select(m => m.Detail)));
            s.Answering(nameof(IOutlookSession.GetProfileName), _ => RunsWithProfile);
            s.Answering(nameof(IOutlookSession.CountStores), _ => _mailboxes.Count);
            s.Answering(nameof(IOutlookSession.GetAccounts), _ => (IReadOnlyList<ComAccountInfo>)Array.Empty<ComAccountInfo>());
            s.Answering(nameof(IOutlookSession.TryDescribeFolder), args =>
            {
                if (NoWordOnAFolder != null)
                {
                    throw NoWordOnAFolder;
                }

                Step("describe");
                Mailbox? top = _mailboxes.FirstOrDefault(m => TestFolders.RootEntryId(m.Key) == (string?)args![0]);
                if (top != null)
                {
                    args![1] = null;
                    return new ComFolderDetail(
                        (string)args[0]!, top.Name, Array.Empty<string>(), top.Name, top.StoreEntryId, (string)args[0]!, defaultItemType: 0,
                        itemCount: 0, unreadCount: 0, isStoreRoot: true, refusedAsTarget: null);
                }

                Folder? folder = _mailboxes.SelectMany(m => m.Folders).FirstOrDefault(f => f.OpensBy((string?)args![0]));
                return TestFolders.Describe(args, folder?.Mailbox.StoreEntryId, folder == null ? false : folder.HoldsMailToSend, folder?.Mailbox.Name,
                    folder != null && IsOutbox(folder) ? SpecialFolderGuards.TargetIsOutbox : null, folder?.NamesGiven);
            });
            s.Answering(nameof(IOutlookSession.TryCreateFolder), args => MakeFolder(args!));
            s.Answering(nameof(IOutlookSession.TryMoveItemToFolder), args => Move((string)args![0]!, (string)args[2]!, (bool)args[4]!, out args[3]));
            s.Answering(nameof(IOutlookSession.TryGetMailInfo), args => InfoOf((string)args![0]!));
            s.Answering(nameof(IOutlookSession.TryResolveOrCreateArchiveFolder), args => ArchiveOf(MailboxOf((string)args![0]!, (string?)args[1], out args[3]), out args[2]));
            s.Answering(nameof(IOutlookSession.ListFolderPaths), args =>
            {
                Step("list folders");
                return PathsOf(MailboxOf((string)args![0]!, (string?)args[1], out _));
            });
            s.Answering(nameof(IOutlookSession.CountFolders), args => Count((string)args![0]!, (string?)args[2], (bool)args[3]!, (bool)args[5]!));
            s.Answering(nameof(IOutlookSession.CountMailboxes), args => TablesOf((IReadOnlyList<ComMailboxToCount>)args![0]!));
            s.Answering(nameof(IOutlookSession.CountFoldersOnServer), args => OnServers((IReadOnlyList<ComMailboxToCount>)args![0]!));
            s.Answering(nameof(IOutlookSession.ReadFolderRows), args => Rows((string)args![0]!, (string)args[1]!, (int)args[2]!));
            s.Answering(nameof(IOutlookSession.ReadDrafts), args => Open((string)args![0]!, (IReadOnlyList<string>)args[4]!));
            s.Answering(nameof(IOutlookSession.TryGetConversationItems), args => ConversationOf((string)args![0]!, (int)args[2]!, out args[3]));
            s.Answering(nameof(IOutlookSession.TryReadItem), args =>
            {
                args![4] = null;
                return ReadAs!(_mailboxes.SelectMany(m => m.Folders).SelectMany(f => f.InOutlook).Single(m => m.EntryId == (string)args[0]!), (string?)args[1]);
            });
            s.Answering(nameof(IOutlookSession.TryOpenItem), args => OpenById((string)args![0]!, out args[2]));
            s.Answering(nameof(IOutlookSession.FindMails), args => MailsIn(
                MailboxOf((string)args![0]!, (string?)args[1], out args[4]), (IReadOnlyList<string>)args[2]!, (ComMailMarks)args[3]!, ref args[4]));
            s.Answering(nameof(IOutlookSession.SweepFoldersNewerThan), args => Sweep(
                (DateTime)args![0]!, (int)args[1]!, ((SweptStore?)args[3])?.EntryId, (bool)args[4]!, (IReadOnlyDictionary<string, DateTime>?)args[5],
                (string?)args[7], (IReadOnlyCollection<string>?)args[8]));
            s.Answering(nameof(IOutlookSession.ReadConnectionModes), _ => Connection ?? new ComConnectionModes(0, Array.Empty<ComAccountConnection>()));
        });
    }

    /// <summary>A mailbox's folders by their names one below the other, as the session's walk gives them.</summary>
    private static ComFolderPathList PathsOf(Mailbox? mailbox)
    {
        List<Folder> folders = (mailbox?.Folders ?? new()).Where(f => f.OutlookHasIt).ToList();
        return new ComFolderPathList(folders.Where(f => !f.DoesNotOpen).Select(f => f.Path.Split('/')).ToList(), incomplete: folders.Any(f => f.DoesNotOpen));
    }

    internal const long NotSaid = -1;

    /// <summary>What is said of a mailbox whose server is not in <see cref="Servers"/>.</summary>
    internal string NoServerBecause { get; set; } = "the server cannot be reached";

    private IReadOnlyList<ComServerFolders> OnServers(IReadOnlyList<ComMailboxToCount> mailboxes)
    {
        ServersAsked++;
        return mailboxes.Select(asked => Servers.TryGetValue(_mailboxes.First(m => m.StoreEntryId == asked.StoreEntryId).Name, out Dictionary<string, long>? held)
            ? new ComServerFolders(held.Select(f => new ComServerFolder(null, f.Key, f.Value == NotSaid ? null : f.Value, isMailFolder: true, isHidden: false)).ToList(), null)
            : ComServerFolders.NotRead(NoServerBecause)).ToList();
    }

    /// <summary>Each mailbox's folders at once; one that <see cref="GivesNoTable"/> names, or that fails, has no table.</summary>
    private IReadOnlyList<ComFolderCounts?> TablesOf(IReadOnlyList<ComMailboxToCount> mailboxes)
    {
        TablesAsked++;
        return mailboxes.Select(asked =>
        {
            Mailbox mailbox = _mailboxes.Single(m => m.StoreEntryId == asked.StoreEntryId && (!asked.OnlyTheCopyHere || m.Detail.IsCachedExchange == true));
            AskedForItsTable.Add((mailbox.Name, asked.OnlyTheCopyHere));
            Xunit.Assert.Equal(TestFolders.RootEntryId(mailbox.Key), asked.TopFolderEntryId);
            return GivesNoTable(mailbox) ? null : Count(asked.StoreEntryId, null, below: true, untilMail: false, table: true);
        }).ToList();
    }

    /// <summary>The mailbox with this id. Outlook opens one mailbox whichever of its two entries is asked for.</summary>
    private Mailbox? MailboxWith(string storeEntryId) =>
        _mailboxes.Where(m => m.StoreEntryId == storeEntryId).MaxBy(m => m.Folders.Sum(f => f.InOutlook.Count));

    /// <summary>A mailbox as the session finds it: by its id, and by its name where no id is known and one mailbox alone has that name.</summary>
    private Mailbox? MailboxOf(string name, string? storeEntryId, out object? error)
    {
        string? id = storeEntryId, none = null;
        if (id == null)
        {
            List<ComStoreDetail> stores = _mailboxes.Select(m => m.Detail).ToList();
            int at = StoreTwins.OnlyOneNamed(stores, name, out none);
            id = at < 0 ? string.Empty : stores[at].StoreId;
        }

        Mailbox? mailbox = MailboxWith(id);
        error = mailbox == null ? none ?? "StoreNotFound" : null;
        return mailbox;
    }

    private ComFolderCounts Count(string storeEntryId, string? folderEntryId, bool below, bool untilMail, bool table = false)
    {
        Mailbox mailbox = MailboxWith(storeEntryId)!;
        string? top = folderEntryId == null ? null : mailbox.Folders.Single(f => f.OpensBy(folderEntryId)).Path;
        Counted.Add(mailbox.Name + (top == null ? string.Empty : ":" + top));
        Step("folders");
        List<Folder> asked = mailbox.Folders
            .Where(f => f.OutlookHasIt && !f.DoesNotOpen && (top == null || f.Path == top || (below && f.Path.StartsWith(top + "/", StringComparison.Ordinal))))
            .ToList();
        List<Folder> closed = mailbox.Folders.Where(f => f.DoesNotOpen && top == null).ToList();
        bool SyncIssues(Folder folder) => top == null && folder.IsSyncIssues;
        int first = untilMail ? asked.FindIndex(f => f.ForMail && !SyncIssues(f) && !IsOutbox(f) && f.InOutlook.Count > 0) : -1;
        return new ComFolderCounts(
            asked.Take(first < 0 ? asked.Count : first + 1)
                .Select(f => new ComFolderCount(
                    top == null ? f.Path : f.Path[top.Length..].TrimStart('/'), f.Name, table ? f.EntryId : f.FromOutlook,
                    f.CountNotGiven ? null : f.InOutlook.Count + f.CountedAndNotListed, f.ForMail, SyncIssues(f), top == null && IsOutbox(f)))
                .ToList(),
            allRead: closed.Count == 0, mailFound: first >= 0, notRead: closed.Select(f => new ComNotRead(null, f.Path, "COMException 0x80004005")).ToList());
    }

    private ComFolderRows Rows(string folderEntryId, string storeEntryId, int skip)
    {
        Step("mails");
        Folder folder = _mailboxes.SelectMany(m => m.Folders).Single(f => f.OpensBy(folderEntryId));
        Xunit.Assert.Equal(folder.Mailbox.StoreEntryId, storeEntryId);
        return new ComFolderRows(
            folder.InOutlook.Skip(skip).Select(m => new ComFolderRow(m.EntryId, m.Subject, ClassOf(m), m.Size, m.CameInUtc, m.LastChange)).ToList(),
            more: false);
    }

    private IReadOnlyList<ComMailBrief> Open(string folderEntryId, IReadOnlyList<string> entryIds)
    {
        Step("open");
        Folder folder = _mailboxes.SelectMany(m => m.Folders).Single(f => f.OpensBy(folderEntryId));
        Xunit.Assert.Equal(OutlookComSession.DraftsFolderKind, KindOf(folder));
        List<Mail> mails = folder.InOutlook.Where(m => entryIds.Contains(m.EntryId)).ToList();
        Opened.AddRange(mails.Select(m => m.Subject));
        return mails.Select(m => BriefOf(folder, m with { Body = m.Whole ?? m.Body, Cut = false, Fields = m.WholeFields }, KindOf(folder))).ToList();
    }

    /// <summary>A folder at the top of a mailbox: made, or the id of the one that is there. The last argument is the reason, as in the session.</summary>
    private ComFolderDetail? MakeFolder(object?[] args)
    {
        Step("make");
        Mailbox mailbox = _mailboxes.Single(m => TestFolders.RootEntryId(m.Key) == (string)args[0]!);
        string name = (string)args[1]!;
        Folder? there = mailbox.Folders.FirstOrDefault(f => string.Equals(f.Path, name, StringComparison.OrdinalIgnoreCase));
        args[2] = FolderRefused ?? (there == null ? null : "FolderExists:" + there.EntryId);
        return args[2] == null ? TestFolders.Describe(new object?[] { mailbox.Holding(this, name, 0).EntryId, null }, mailbox.StoreEntryId, storeName: mailbox.Name) : null;
    }

    /// <summary>One mail to another folder, where it has another id, as in Outlook. The index knows nothing of it.</summary>
    private ComMoveItemResult? Move(string entryId, string targetFolderEntryId, bool anyClass, out object? error)
    {
        Step("move");
        List<Folder> folders = _mailboxes.SelectMany(m => m.Folders).ToList();
        Folder? from = FolderOf(entryId);
        if (from == null)
        {
            error = "ItemNotFound";
            return null;
        }

        Mail mail = from.InOutlook.Single(m => m.EntryId == entryId);
        Folder to = folders.Single(f => f.OpensBy(targetFolderEntryId));
        error = mail.NoMail && !anyClass ? "NotAMailItem" : from.Mailbox != to.Mailbox ? "CrossStoreTarget:" + from.Mailbox.Name : MoveRefused(mail);
        if (error != null)
        {
            return null;
        }

        from.InOutlook.Remove(mail);
        Mail moved = Put(to, mail.Subject, mail.ReceivedUtc, mail.Body, size: mail.Size, noMail: mail.NoMail);
        return new ComMoveItemResult(
            mail.EntryId, moved.EntryId, from.Mailbox.Name, from.Path, to.Path, Array.Empty<string>(), from.EntryId, to.EntryId);
    }

    private Folder? FolderOf(string entryId) =>
        _mailboxes.SelectMany(m => m.Folders).FirstOrDefault(f => f.InOutlook.Any(m => m.EntryId == entryId));

    private ComDraftInfo? InfoOf(string entryId)
    {
        Folder? folder = FolderOf(entryId);
        return folder == null ? null : new ComDraftInfo(
            entryId, folder.Mailbox.Name, folder.Mailbox.StoreEntryId, folder.Name, folder.EntryId, folder.InOutlook.Single(m => m.EntryId == entryId).Subject,
            null, null, null, Array.Empty<ComRecipientInfo>());
    }

    /// <summary>A mailbox's Archive folder, made where there is none.</summary>
    private ComArchiveFolderInfo? ArchiveOf(Mailbox? mailbox, out object? created)
    {
        created = null;
        if (mailbox == null)
        {
            return null;
        }

        Folder? archive = mailbox.Folders.FirstOrDefault(f => f.Path == "Archive");
        created = archive == null ? "Archive" : null;
        archive ??= mailbox.Holding(this, "Archive", 0);
        return new ComArchiveFolderInfo(mailbox.Name, mailbox.StoreEntryId, archive.EntryId, "Archive", "Archive", "designated");
    }

    /// <summary>The check of new mail: the default folders of the mailboxes asked for, or one folder with what is below it, the top of a mailbox too.</summary>
    private ComSweepResult Sweep(
        DateTime sinceUtc, int cap, string? onlyStore, bool below, IReadOnlyDictionary<string, DateTime>? perStoreSinceUtc, string? folderEntryId,
        IReadOnlyCollection<string>? leaveOut)
    {
        Step("sweep");
        Swept.Add((onlyStore, sinceUtc, perStoreSinceUtc));

        // As the session does it: a mailbox by its id, whatever its name, and one that Outlook lists twice through one entry.
        int[] kept = StoreTwins.KeptEntryOf(_mailboxes.Select(m => m.Detail).ToList());
        Mailbox? all = folderEntryId == null ? null : _mailboxes.FirstOrDefault(m => TestFolders.RootEntryId(m.Key) == folderEntryId);
        Folder? top = folderEntryId == null || all != null ? null : _mailboxes.SelectMany(m => m.Folders).Single(f => f.OpensBy(folderEntryId));
        List<Folder> folders = _mailboxes
            .Where((m, i) => m.Detail.OpenFailure == null
                && (all != null ? m == all : top != null || (kept[i] < 0 && (onlyStore == null ? leaveOut?.Contains(m.StoreEntryId) != true : m.StoreEntryId == onlyStore))))
            .SelectMany(m => m.Folders)
            .Where(f => f.OutlookHasIt && (f.PathUnknown || !NotSearchableFolder.Holds(f.Names))
                && (all != null || top == null ? all != null || KindOf(f) != null : f == top || (below && f.Mailbox == top.Mailbox && f.Path.StartsWith(top.Path + "/", StringComparison.Ordinal))))
            .ToList();
        SweptMailboxes.UnionWith(folders.Select(f => f.Mailbox.Name));
        List<Folder> notGiven = folders.Where(f => f.NotGiven).ToList();
        folders.RemoveAll(notGiven.Contains);
        List<ComMailBrief> read = new();
        List<Folder> cappedFolders = new();
        List<string> readWhole = new();
        foreach (Folder folder in folders)
        {
            bool whole = OutlookComSession.IsReadWhole(KindOf(folder));
            int most = whole ? OutlookComSession.WholeFolderCap : cap;
            DateTime since = perStoreSinceUtc != null && perStoreSinceUtc.TryGetValue(folder.Mailbox.StoreEntryId, out DateTime own) ? own : sinceUtc;
            List<Mail> found = folder.InOutlook.Where(m => whole || m.ReceivedUtc >= since).OrderByDescending(m => whole ? m.LastChange : m.ReceivedUtc).Take(most).ToList();
            if (found.Count == most)
            {
                cappedFolders.Add(folder);
            }
            else if (whole)
            {
                readWhole.Add(folder.FromOutlook);
            }

            read.AddRange(found.Select(m => BriefOf(
                folder, whole && ListsGiveNoConversationId ? m with { Conversation = null } : m, KindOf(folder), whole)));
        }

        return new ComSweepResult(
            read, folders.Count, notGiven.Count, folders.Select(f => f.Mailbox.Name + "/" + f.Path).ToList(),
            itemCappedFolders: cappedFolders.Select(f => f.Mailbox.Name + "/" + f.Path).ToList(),
            storesRead: folders.Select(f => f.Mailbox.StoreEntryId).Distinct().ToList(),
            foldersStoppedEarly: cappedFolders.Select(f => f.FromOutlook).ToList(), foldersReadWhole: readWhole,
            draftsNotRead: notGiven.Where(f => KindOf(f) == OutlookComSession.DraftsFolderKind).Select(f => f.Mailbox.StoreEntryId).ToList());
    }

    /// <summary>When a mail that waits was begun: ten minutes before its last change.</summary>
    internal static DateTime Made(Mail mail) => mail.LastChange.AddMinutes(-10);

    private static ComMailBrief BriefOf(Folder folder, Mail mail, string? kind, bool fromTheList = false) => new(
        mail.EntryId, folder.Mailbox.Name, folder.Mailbox.StoreEntryId, folder.Name, kind, mail.Subject, "Bob", "bob@example.com",
        mail.CameInUtc, isRead: true, mail.HasAttachments, mail.Size, mail.Body, ClassOf(mail),
        bodyTruncated: mail.Cut || mail.HeaderOnly ? true : null, folder.FromOutlook, folder.PathUnknown ? null : folder.Path,
        mail.Fields ?? new ComSearchFields(
            null, null, null, null, null, senderAddressesKnown: true, recipientsComplete: true, recipientAddressesKnown: true, attachmentsComplete: true,
            othersComplete: true),
        conversationId: mail.Conversation,
        createdTime: fromTheList ? Made(mail) : null,
        changedTime: fromTheList ? mail.LastChange : null,
        headerOnly: mail.HeaderOnly ? true : null);

    /// <summary>
    /// Outlook's own conversation of a mail: those of its mailbox with the same ID; without an ID, that mail alone. Of one that waits
    /// in the Outbox there is none.
    /// </summary>
    private ComConversation? ConversationOf(string entryId, int most, out object? error)
    {
        Step("conversation");
        Folder folder = _mailboxes.SelectMany(m => m.Folders).Single(f => f.InOutlook.Any(m => m.EntryId == entryId));
        error = IsOutbox(folder) ? ComErrorTokens.WaitsInOutbox : null;
        if (error != null)
        {
            return null;
        }

        Mail asked = folder.InOutlook.Single(m => m.EntryId == entryId);
        Mailbox mailbox = folder.Mailbox;
        List<ComMailBrief> members = mailbox.Folders
            .Where(f => !OutsideAConversation.Contains(f.Path) || f == folder)
            .SelectMany(f => f.InOutlook
                .Where(m => m == asked || (asked.Conversation != null && m.Conversation == asked.Conversation && !OutsideAConversation.Contains(f.Path)))
                .Where(m => !MissingFromConversations.Contains(m))
                .Select(m => BriefOf(f, m with { Body = null, Cut = false }, null)))
            .OrderBy(m => m.ReceivedTime)
            .ToList();
        return new ComConversation(
            members.TakeLast(most).ToList(), members.Count > most, asked.Conversation, mailbox.StoreEntryId, mailbox.Name,
            asked.Conversation == null ? ComConversation.NoConversation : ConversationNotWhole,
            mailbox.Folders.Where(f => OutsideAConversation.Contains(f.Path)).Select(f => new ComDefaultFolderInfo(f.FromOutlook, f.Name)).ToList());
    }

    /// <summary>
    /// Whether Outlook knows the ids of the index, as it does of a data file. An entry's own mail opens by one then, and one that was moved
    /// or deleted is not there; a mailbox on Exchange refuses them all.
    /// </summary>
    internal bool TakesTheIdsOfTheIndex { get; set; }

    private ComOpenResult? OpenById(string entryId, out object? error)
    {
        Step("find");
        Mail? mail = !TakesTheIdsOfTheIndex ? null : _mailboxes.SelectMany(m => m.Folders).SelectMany(f => f.InOutlook)
            .SingleOrDefault(m => string.Equals(m.EntryId, entryId, StringComparison.OrdinalIgnoreCase));
        error = mail != null ? null : TakesTheIdsOfTheIndex ? "COMException 0x8004010F" : "COMException 0x80040107";
        return mail == null ? null : new ComOpenResult(mail.EntryId, mail.Subject, mail.CameInUtc, 43);
    }

    /// <summary>The mails of a folder that can be the one asked for, as the session gives them.</summary>
    private static IReadOnlyList<ComMailCandidate> MailsIn(Mailbox? mailbox, IReadOnlyList<string> path, ComMailMarks asked, ref object? error)
    {
        if (mailbox == null)
        {
            return Array.Empty<ComMailCandidate>();
        }

        Folder? folder = mailbox.Folders.SingleOrDefault(f => f.Path == string.Join("/", path));
        List<ComMailCandidate> found = (folder?.InOutlook ?? new List<Mail>())
            .Select(m => new ComMailCandidate(m.EntryId, folder!.Mailbox.StoreEntryId, new ComMailMarks(m.Subject, m.CameInUtc, m.Size, new[] { "Bob" }, new[] { "bob@example.com" })))
            .Where(m => SameMail.CanBe(asked, m.Marks))
            .ToList();
        error = found.Count > 0 ? null : folder == null ? "FolderNotFound" : HitLocator.NoSuchMail;
        return found;
    }

    private static string ClassOf(Mail mail) => mail.NoMail ? "REPORT.IPM.Note.NDR" : "IPM.Note";

    private static bool IsOutbox(Folder folder) => KindOf(folder) == OutlookComSession.WholeSweptFolderKind;

    private static string? KindOf(Folder folder) => folder.Path switch
    {
        "Inbox" => "inbox",
        "Sent Items" => "sent",
        "Deleted Items" => "deleted",
        "Junk Email" => "junk",
        "Outbox" => OutlookComSession.WholeSweptFolderKind,
        "Drafts" => OutlookComSession.DraftsFolderKind,
        _ => null,
    };

    // ------------------------------------------------------------------ Windows Search

    private sealed class Indexer : IWindowsSearch
    {
        private readonly SearchWorld _world;

        internal Indexer(SearchWorld world) => _world = world;

        public bool? IsRunning() => _world.Windows.Running;

        public bool? IsDisabled() => _world.WindowsSearchIsDisabled;

        public WindowsSearchReading Read() => _world.Windows;

        public bool? Indexes(string url) => _world.InWindowsSearchScope(url);

        IReadOnlyList<bool> IWindowsSearch.ReadAgain(IReadOnlyList<string> urls)
        {
            _world.ReadAgain.AddRange(urls);
            return urls.Select(_ => _world.TakesReadAgain).ToList();
        }
    }

    private sealed class Entries : IIndexClient
    {
        private readonly SearchWorld _world;

        internal Entries(SearchWorld world) => _world = world;

        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            string? scope = IndexRows.ScopeOf(sql);
            if (sql.Contains("DIRECTORY=", StringComparison.Ordinal))
            {
                _world.Step("places");
                return IndexRows.Urls(_world._mailboxes.Concat(_world._onlyInTheIndex).Select(m => m.IndexPrefix).OfType<string>().Distinct().ToArray());
            }

            if (sql.StartsWith("GROUP ON", StringComparison.Ordinal))
            {
                bool older = Limits.IsMatch(sql);
                _world.Step(older ? "older" : "count");
                return Held(scope, sql).GroupBy(e => PathOf(e.Folder))
                    .Select(g => Row(("System.ItemFolderPathDisplay", g.Key), (WsSqlBuilder.FolderCountColumn, g.Count())))
                    .Take(maxRows).ToList();
            }

            if (sql.Contains("System.DateModified", StringComparison.Ordinal))
            {
                _world.Step("entries");
                _world.SecondsForAFolder.Add(commandTimeoutSeconds);
                return Held(scope, sql).Select(e => Row(
                    ("System.ItemUrl", UrlOf(e.Folder, e.Mail)), ("System.Subject", e.Mail.Subject), ("System.Size", (decimal)e.Mail.Size),
                    ("System.Message.DateReceived", e.Mail.CameInUtc), ("System.DateModified", e.Mail.LastChange))).ToList();
            }

            if (sql.Contains("System.Message.DateReceived FROM SystemIndex", StringComparison.Ordinal))
            {
                return Held(scope, sql).OrderByDescending(e => e.Mail.ReceivedUtc).Take(1)
                    .Select(e => Row(("System.Message.DateReceived", e.Mail.ReceivedUtc))).ToList();
            }

            if (sql.Contains("System.ProviderItemID=", StringComparison.Ordinal))
            {
                // Where a folder has no row of its own it is looked up in Outlook.
                return Folders(scope, string.Empty)
                    .Where(f => _world.FoldersHaveRows
                        && sql.Contains("'" + OutlookIds.PstProviderItemId(Convert.FromHexString(f.EntryId)) + "'", StringComparison.Ordinal))
                    .Select(f => Row(("System.ItemUrl", UrlOf(f)))).ToList();
            }

            if (!sql.Contains(string.Join(", ", WsSqlBuilder.SelectColumns), StringComparison.Ordinal))
            {
                // Which rows there are: a sample of a place, or whether it holds any.
                return Held(scope, sql).Take(maxRows).Select(e => Row(("System.ItemUrl", UrlOf(e.Folder, e.Mail)))).ToList();
            }

            Match address = Addresses.Match(sql);
            if (!address.Success)
            {
                _world.Searched.Add(sql);
                _world.Step("search");
            }

            bool everything = !sql.Contains(Word, StringComparison.OrdinalIgnoreCase);
            Match conversation = Conversations.Match(sql);
            return Held(scope, sql).Where(e => everything || (e.Mail.Subject + " " + e.Mail.Whole).Contains(Word, StringComparison.OrdinalIgnoreCase))
                .Where(e => !conversation.Success || e.Mail.Conversation == conversation.Groups[1].Value)
                .Select(e => (e.Mail.ReceivedUtc, Url: UrlOf(e.Folder, e.Mail), e.Mail, Kind: (string?)(e.Folder.ForMail ? "email" : "contact")))
                .Concat(Folders(scope, sql).SelectMany(f => f.AttachmentsInIndex.Select(a => (
                    a.Of.ReceivedUtc, Url: UrlOf(f, a.Of) + "/at=" + EntryIdCodec.EncodeBytes(new byte[] { 1 }) + ":" + a.FileName, Mail: a.Of, a.Kind))))
                .Where(r => !address.Success || r.Url == address.Groups[1].Value)
                .OrderByDescending(r => r.ReceivedUtc)
                .Take(maxRows)
                .Select(r => Row(
                    ("System.ItemUrl", r.Url), ("System.Kind", r.Kind == null ? null : new[] { r.Kind }), ("System.Subject", r.Mail.Subject),
                    ("System.Size", (decimal)r.Mail.Size), ("System.Message.DateReceived", r.Mail.CameInUtc), ("System.IsRead", true), ("System.Message.HasAttachments", r.Mail.HasAttachments),
                    ("System.Message.ConversationID", r.Mail.Conversation), ("System.Search.AutoSummary", r.Mail.Body)))
                .ToList();
        }

        private IEnumerable<Folder> Folders(string? scope, string sql)
        {
            List<string> paths = Paths.Matches(sql).Select(m => m.Groups[1].Value.Replace("''", "'", StringComparison.Ordinal)).ToList();
            return _world._mailboxes.Concat(_world._onlyInTheIndex)
                .Where(m => m.IndexPrefix != null)
                .SelectMany(m => m.Folders)
                .Where(f => (scope == null || (UrlOf(f) + "/").StartsWith(scope, StringComparison.OrdinalIgnoreCase))
                    && (paths.Count == 0 || paths.Contains(PathOf(f), StringComparer.OrdinalIgnoreCase)));
        }

        private IEnumerable<(Folder Folder, Mail Mail)> Held(string? scope, string sql)
        {
            static List<(string Sign, DateTime Moment)> LimitsIn(string sql) => Limits.Matches(sql)
                .Select(m => (m.Groups[1].Value, DateTime.Parse(
                    m.Groups[2].Value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal)))
                .ToList();
            List<List<(string Sign, DateTime Moment)>> periods = SomeTimes.Matches(sql).Select(m => LimitsIn(m.Value)).ToList();
            List<(string Sign, DateTime Moment)> limits = LimitsIn(SomeTimes.Replace(sql, string.Empty));
            bool undated = sql.Contains("System.Message.DateReceived IS NULL", StringComparison.Ordinal);
            return Folders(scope, sql)
                .SelectMany(f => f.InIndex.Select(m => (f, m)))
                .Where(e => limits.All(l => l.Sign == "<" ? !(e.m.CameInUtc >= l.Moment) : e.m.CameInUtc >= l.Moment))
                .Where(e => limits.Count > 0 || (periods.Count == 0 && !undated) || (e.m.CameInUtc == null
                    ? undated
                    : periods.Any(p => e.m.CameInUtc >= p[0].Moment && e.m.CameInUtc < p[1].Moment)));
        }

        private static string PathOf(Folder folder) => "/" + folder.Mailbox.IndexName + "/" + folder.IndexPath;

        /// <summary>Below a store its own folders stand under 0, and a shared mailbox's under 1.</summary>
        internal static string UrlOf(Folder folder) => folder.Mailbox.IndexPrefix + (folder.Mailbox.SharedUnder == null ? "/0/" : "/1/") + (folder.Address ?? folder.IndexPath);

        /// <summary>The mail's own id, with four bytes of Windows Search's own in front (<see cref="InFrontOfAnId"/>).</summary>
        internal static string UrlOf(Folder folder, Mail mail) =>
            UrlOf(folder) + "/" + EntryIdCodec.EncodeBytes(InFrontOfAnId.Concat(Convert.FromHexString(mail.EntryId).Skip(InFrontOfAnId.Length)).ToArray());

        /// <summary>None that a real index was seen to write, so that nothing here comes out right by these four bytes.</summary>
        private static readonly byte[] InFrontOfAnId = { 0xEF, 0x01, 0x02, 0x03 };

        private static IReadOnlyDictionary<string, object?> Row(params (string Name, object? Value)[] columns)
            => IndexRows.Columns(columns);
    }

    /// <summary>A mail as <c>read</c> gets it from Outlook.</summary>
    internal static ComItemDetail Detail(Mail mail, Folder folder, string body, string? folderPath = null)
    {
        return new ComItemDetail(
            entryId: mail.EntryId,
            storeDisplayName: folder.Mailbox.Name,
            folderPath: folderPath ?? "\\\\" + folder.Mailbox.Name + "\\" + folder.Path,
            itemClass: 43,
            subject: mail.Subject,
            senderName: "Bob",
            senderAddress: "bob@example.com",
            receivedTime: mail.ReceivedUtc,
            sentTime: mail.ReceivedUtc,
            recipients: Array.Empty<ComRecipientInfo>(),
            body: body,
            bodyOrigin: "text",
            attachments: Array.Empty<ComAttachmentInfo>(),
            sizeBytes: mail.Size,
            isRead: true,
            conversationId: null,
            internetMessageId: null,
            headers: null);
    }
}

/// <summary>The list of mailboxes left out, in memory; <see cref="AnotherServerWasFirst"/>: the mark is already gone when it is taken away.</summary>
internal sealed class LeftOutInMemory : ILeftOutMailboxes
{
    internal LeftOutInMemory(params SearchWorld.Mailbox[] mailboxes)
    {
        Marks.AddRange(mailboxes.Select(m => new LeftOutMailbox
        {
            StoreEntryId = m.StoreEntryId, Name = m.Name, Reason = "notInTheIndex", SinceUtc = SearchWorld.Noon.AddDays(-3),
        }));
    }

    internal List<LeftOutMailbox> Marks { get; } = new();

    internal bool AnotherServerWasFirst { get; set; }

    public IReadOnlyList<LeftOutMailbox> Read() => Marks.ToList();

    public void LeaveOut(LeftOutMailbox mailbox) => Marks.Add(mailbox);

    /// <summary>How often somebody asked to take a mark away, whether or not there was one.</summary>
    internal int AskedToTakeBack { get; private set; }

    public bool TakeBack(string storeEntryId)
    {
        AskedToTakeBack++;
        return Marks.RemoveAll(m => m.StoreEntryId == storeEntryId) > 0 && !AnotherServerWasFirst;
    }

    public bool TakeBackNow(string storeEntryId)
    {
        _ = TakeBack(storeEntryId);
        return true;
    }
}
