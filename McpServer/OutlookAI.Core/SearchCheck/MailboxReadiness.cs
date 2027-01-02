// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.SearchCheck
{
    /// <summary>Why a mailbox cannot be judged by comparing Outlook with the index.</summary>
    public enum MailboxObstacle
    {
        /// <summary>Outlook does not open it.</summary>
        NotOpened = 0,

        /// <summary>Outlook keeps none of it on this PC: it is read from the server. An Online Archive always is.</summary>
        NotKeptOnThisPc = 1,

        /// <summary>Outlook keeps only the mail of its offline period on this PC.</summary>
        KeptOnlyPartly = 2,

        /// <summary>How much of it Outlook keeps on this PC would not read.</summary>
        OfflinePeriodUnknown = 3,

        /// <summary>Outlook has no connection to its server, so mail can be missing on this PC.</summary>
        NotConnected = 4,

        /// <summary>Outlook downloads headers only: the text of its mail is not on this PC.</summary>
        HeadersOnly = 5,

        /// <summary>Whether Outlook is connected to its server would not read.</summary>
        ConnectionUnknown = 6,

        /// <summary>Windows Search is told to leave it out.</summary>
        LeftOutOfWindowsSearch = 7,

        /// <summary>Whether Windows Search is told to index it would not read.</summary>
        WindowsSearchScopeUnknown = 8,

        /// <summary>The index holds nothing under its name, and it holds mail.</summary>
        NotInTheIndex = 9,

        /// <summary>The index cannot tell its mail from another mailbox's.</summary>
        SharesItsIndexStore = 10,

        /// <summary>Not all of its folders were read, so a folder can be missing from the comparison.</summary>
        FoldersNotAllRead = 11,

        /// <summary>A shared mailbox or an Online Archive of which the index holds nothing. Whether it is kept on this PC Outlook does not say.</summary>
        SharedNotInTheIndex = 12,

        /// <summary>A data file of which the index holds nothing where it is now, and one of its name at another place.</summary>
        IndexedAtAnotherPlace = 13,

        /// <summary>
        /// An IMAP or Outlook.com mailbox. Outlook says of its store what it says of a data file
        /// (<c>ExchangeStoreType</c> 3), but it is a copy of what the server holds, and how many months of it are here
        /// ("Mail to keep offline") does not read.
        /// </summary>
        SyncedWithItsServer = 14,

        /// <summary>
        /// An Exchange mailbox of which this PC holds not one mail. It can be empty, and it can be an account that was just
        /// added: its folders are there before its mail.
        /// </summary>
        NoMailHereYet = 15,

        /// <summary>
        /// Outlook is set to keep all its mail on this PC, and runs since before that was set. It reads the setting when it
        /// starts, so until then only the mail of the old offline period is here.
        /// </summary>
        OutlookNotRestarted = 16,

        /// <summary>
        /// Its server holds mail that is not on this PC, by the server's own numbers (<see cref="ServerCounts"/>): Outlook is still
        /// fetching it, or does not.
        /// </summary>
        NotAllHereYet = 17,

        /// <summary>
        /// Public folders, of an organization's Exchange. Outlook reads them from their server, and its own search covers them only one folder at a
        /// time. So a search over everything leaves them out and says so, and one in them alone refuses.
        /// </summary>
        PublicFolders = 18,

        /// <summary>
        /// Not all of its folders can be read, however often that is tried: Outlook does not open one or gives no number for it,
        /// one is nested too deep, or there are more than are counted.
        /// </summary>
        FoldersStayUnread = 19,
    }

    /// <summary>What is known of one mailbox before its mails are compared. Null is "would not read", never a guess.</summary>
    public sealed class MailboxFacts
    {
        /// <summary>False when Outlook does not open the store.</summary>
        public bool Opened { get; set; } = true;

        /// <summary>
        /// True for an Exchange mailbox, false for a data file of this PC. Null, a store whose kind would not read, is
        /// held to the Exchange questions: it cannot be shown to be a file.
        /// </summary>
        public bool? IsExchange { get; set; }

        /// <summary>Whether it is another person's or a shared mailbox, or an Online Archive (OlExchangeStoreType 1).</summary>
        public bool IsShared { get; set; }

        /// <summary>Whether it is no mailbox but an organization's public folders (OlExchangeStoreType 2).</summary>
        public bool IsPublicFolders { get; set; }

        /// <summary>
        /// Of a store that is not Exchange: whether an account that keeps a copy of its server's mail delivers to it - IMAP
        /// or Outlook.com - and not a POP3 account or none. Null when the accounts did not read.
        /// </summary>
        public bool? IsServerCopy { get; set; } = false;

        /// <summary>
        /// Whether Outlook keeps it on this PC: <c>Store.IsCachedExchange</c>, and for a shared mailbox also that the index
        /// holds it, because Outlook says "not cached" of one that is.
        /// </summary>
        public bool? IsCached { get; set; }

        /// <summary>Whether Outlook keeps all its mail on this PC, by the offline period.</summary>
        public bool? KeepsAllMail { get; set; }

        /// <summary>With <see cref="KeepsAllMail"/> false: whether the period is All and only Outlook has not been restarted since.</summary>
        public bool WaitsForRestart { get; set; }

        /// <summary>
        /// How many mails its server holds that are not on this PC, in the folders asked about; 0 when all of it is here, and null when the
        /// server was not asked or did not say.
        /// </summary>
        public long? OnServerOnly { get; set; }

        /// <summary>OlExchangeConnectionMode of the account it belongs to.</summary>
        public int? ConnectionMode { get; set; }

        /// <summary>Whether Windows Search is told to index it.</summary>
        public bool? InWindowsSearchScope { get; set; }

        /// <summary>Whether an index store was tied to it.</summary>
        public bool InTheIndex { get; set; }

        /// <summary>
        /// For a data file that is not in the index: whether the index holds one of its name that no open mailbox answers
        /// to. The index tells files apart by their place, so that is what it keeps of a file that was moved.
        /// </summary>
        public bool IndexedAtAnotherPlace { get; set; }

        /// <summary>Whether the index store that carries its name and hash is another mailbox's too.</summary>
        public bool SharesItsIndexStore { get; set; }

        /// <summary>Whether any of the mail folders asked about is not empty.</summary>
        public bool HoldsMail { get; set; }

        /// <summary>Whether the whole mailbox holds not one mail on this PC, outside the folders asked about too.</summary>
        public bool IsEmpty { get; set; }

        /// <summary>Whether all its folders were read, and counted.</summary>
        public bool FoldersAllRead { get; set; } = true;

        /// <summary>With <see cref="FoldersAllRead"/> false: whether waiting does not change that.</summary>
        public bool FoldersStayUnread { get; set; }
    }

    /// <summary>Whether a mailbox can be judged at all.</summary>
    public static class MailboxReadiness
    {
        /// <summary>
        /// What nobody knows of an Exchange mailbox whose server did not say how much it holds, because Outlook has no word for it. It is said
        /// beside the verdict and is no obstacle, or no Exchange mailbox could be judged while its server is busy. Only one of which nothing
        /// is here yet is not judged (<see cref="MailboxObstacle.NoMailHereYet"/>).
        /// </summary>
        public const string DownloadNotEstablished = "Outlook does not say whether it has finished downloading this mailbox";

        /// <summary>
        /// Whether the server's own numbers can say more of this mailbox: it is kept on this PC, connected, and nothing stands against
        /// it but that nobody knows whether all of it is here.
        /// </summary>
        internal static bool ServerDecides(MailboxFacts facts)
        {
            return facts.Opened && facts.IsExchange != false && facts.IsCached == true
                && ObstaclesOf(facts).All(o => o is MailboxObstacle.NoMailHereYet or MailboxObstacle.OfflinePeriodUnknown);
        }

        /// <summary>
        /// For which obstacles a search answers all the same. Then only what is on the server alone is not known, and the mail on this PC is
        /// held against the index as ever. The first such search is held back with that, and the same one with the code of that refusal
        /// answers and says it first (<c>MailService.Gaps.cs</c>).
        /// </summary>
        internal static bool IsGap(MailboxObstacle obstacle) =>
            obstacle is MailboxObstacle.NotConnected or MailboxObstacle.SyncedWithItsServer or MailboxObstacle.NotAllHereYet;

        /// <summary>Whether Outlook says that it is connected, whatever it downloads.</summary>
        internal static bool IsConnected(int? mode) => ReadConnection(mode) == MailboxConnection.Connected || ReadConnection(mode) == MailboxConnection.HeadersOnly;

        /// <summary>Everything that stands against a mailbox, the most basic first; empty when nothing does.</summary>
        public static IReadOnlyList<MailboxObstacle> ObstaclesOf(MailboxFacts facts)
        {
            if (facts == null)
            {
                throw new ArgumentNullException(nameof(facts));
            }

            // Of a mailbox without a single mail none can be missing, whatever the index knows of it.
            bool mayHoldMail = facts.HoldsMail || !facts.FoldersAllRead;
            List<MailboxObstacle> found = new List<MailboxObstacle>();
            if (!facts.Opened)
            {
                found.Add(MailboxObstacle.NotOpened);
                return found;
            }

            if (facts.IsPublicFolders)
            {
                found.Add(MailboxObstacle.PublicFolders);
                return found;
            }

            if (facts.IsExchange == false)
            {
                if (facts.IsServerCopy != false)
                {
                    found.Add(facts.IsServerCopy == true ? MailboxObstacle.SyncedWithItsServer : MailboxObstacle.OfflinePeriodUnknown);
                }
            }
            else
            {
                // Of a mailbox Outlook reads from its server "no mail" is what the server says. It says "not cached" of a shared
                // mailbox that is kept here too, so of that one nobody knows.
                if (facts.IsEmpty && facts.OnServerOnly == null && (facts.IsShared || facts.IsCached != false))
                {
                    found.Add(MailboxObstacle.NoMailHereYet);
                }

                if (facts.IsCached != true)
                {
                    // Nothing of it is on this PC, or that cannot be shown: the other questions have no answer.
                    if (mayHoldMail)
                    {
                        found.Add(facts.IsShared ? MailboxObstacle.SharedNotInTheIndex : MailboxObstacle.NotKeptOnThisPc);
                    }

                    return found;
                }

                // Before the offline period: with a longer one the older mail comes without its text too.
                MailboxConnection connection = ReadConnection(facts.ConnectionMode);
                if (connection == MailboxConnection.HeadersOnly)
                {
                    found.Add(MailboxObstacle.HeadersOnly);
                }

                if (facts.OnServerOnly > 0)
                {
                    found.Add(MailboxObstacle.NotAllHereYet);
                }
                else if (facts.KeepsAllMail == null && facts.OnServerOnly == null)
                {
                    found.Add(MailboxObstacle.OfflinePeriodUnknown);
                }
                else if (facts.KeepsAllMail == false)
                {
                    found.Add(facts.WaitsForRestart ? MailboxObstacle.OutlookNotRestarted : MailboxObstacle.KeptOnlyPartly);
                }

                if (connection == MailboxConnection.Unknown || connection == MailboxConnection.Disconnected)
                {
                    found.Add(connection == MailboxConnection.Unknown ? MailboxObstacle.ConnectionUnknown : MailboxObstacle.NotConnected);
                }
            }

            if (mayHoldMail && facts.InWindowsSearchScope == false)
            {
                found.Add(MailboxObstacle.LeftOutOfWindowsSearch);
            }
            else if (mayHoldMail)
            {
                if (facts.InWindowsSearchScope == null)
                {
                    found.Add(MailboxObstacle.WindowsSearchScopeUnknown);
                }

                if (facts.SharesItsIndexStore)
                {
                    found.Add(MailboxObstacle.SharesItsIndexStore);
                }
                else if (!facts.InTheIndex && facts.HoldsMail)
                {
                    found.Add(facts.IndexedAtAnotherPlace ? MailboxObstacle.IndexedAtAnotherPlace : MailboxObstacle.NotInTheIndex);
                }
            }

            if (!facts.FoldersAllRead)
            {
                found.Add(facts.FoldersStayUnread ? MailboxObstacle.FoldersStayUnread : MailboxObstacle.FoldersNotAllRead);
            }

            return found;
        }

        /// <summary>
        /// OlExchangeConnectionMode (Microsoft): 100 offline, 200 cached offline, 300 disconnected, 400 cached
        /// disconnected, 500 cached with headers only, 600 cached headers first, 700 cached full, 800 online. 0 is "no
        /// Exchange", which for an Exchange mailbox says nothing.
        /// </summary>
        private static MailboxConnection ReadConnection(int? mode)
        {
            switch (mode)
            {
                case 100:
                case 200:
                case 300:
                case 400:
                    return MailboxConnection.Disconnected;
                case 500:
                    return MailboxConnection.HeadersOnly;
                case 600:
                case 700:
                case 800:
                    return MailboxConnection.Connected;
                default:
                    return MailboxConnection.Unknown;
            }
        }

        private enum MailboxConnection
        {
            Unknown,
            Disconnected,
            HeadersOnly,
            Connected,
        }

        /// <summary>
        /// The obstacle in words, for a mailbox called <paramref name="mailbox"/>. <paramref name="because"/> is what goes with it
        /// (<see cref="MailboxToJudge.BecauseOf"/>).
        /// </summary>
        public static string Describe(MailboxObstacle obstacle, string mailbox, string? because = null)
        {
            string name = "'" + mailbox + "'";
            string reason = because == null ? "." : ": " + because.TrimEnd('.', ' ') + ".";
            switch (obstacle)
            {
                case MailboxObstacle.NotOpened:
                    return (UnopenedMailbox.IsName(mailbox) ? "Outlook's list has " + mailbox : "Outlook does not open " + name) + reason;
                case MailboxObstacle.NotKeptOnThisPc:
                    return name + " is not kept on this PC but read from its server, so the index does not hold it.";
                case MailboxObstacle.NotAllHereYet:
                    return "Not all mail of " + name + " is on this PC" + reason;
                case MailboxObstacle.KeptOnlyPartly:
                    return "Outlook keeps only part of " + name + " on this PC. The account's setting \"Download email for the past\" has to be All.";
                case MailboxObstacle.OutlookNotRestarted:
                    return "Outlook is set to keep all of " + name + " on this PC and has not been restarted since, so only a part of it is here.";
                case MailboxObstacle.OfflinePeriodUnknown:
                    return "How much of " + name + " Outlook keeps on this PC could not be read.";
                case MailboxObstacle.NotConnected:
                    return "Outlook has no connection to the server of " + name + ", so mail can be missing on this PC.";
                case MailboxObstacle.HeadersOnly:
                    return "Outlook downloads only the headers of " + name + ", so the text of its mail is not on this PC.";
                case MailboxObstacle.ConnectionUnknown:
                    return "Whether Outlook is connected to the server of " + name + " could not be read.";
                case MailboxObstacle.LeftOutOfWindowsSearch:
                    return "Windows Search is set to leave " + name + " out.";
                case MailboxObstacle.WindowsSearchScopeUnknown:
                    return "Whether Windows Search is set to index " + name + " could not be read.";
                case MailboxObstacle.NotInTheIndex:
                    return name + " holds mail on this PC, and Windows Search has not taken it into the index yet.";
                case MailboxObstacle.IndexedAtAnotherPlace:
                    return "The index holds a mail file with the name of " + name + " at another place and none of the file where it is now, "
                        + "as after the file was moved or made anew.";
                case MailboxObstacle.SharedNotInTheIndex:
                    return "The index holds nothing of " + name + ", a shared mailbox or an Online Archive" + reason
                        + " Either Outlook reads " + (because == null ? "it" : "this one") + " from the server, "
                        + "as it always does an Online Archive, or Windows Search has not taken it into the index yet; Outlook does not say which.";
                case MailboxObstacle.SyncedWithItsServer:
                    return name + " is an IMAP or Outlook.com mailbox. How much of it Outlook keeps on this PC could not be read.";
                case MailboxObstacle.NoMailHereYet:
                    return "Outlook holds no mail of " + name + " on this PC. Either the mailbox is empty, or its mail has not come from the server yet; "
                        + "Outlook does not say which.";
                case MailboxObstacle.SharesItsIndexStore:
                    return "The index cannot tell the mail of " + name + " from another mailbox's.";
                case MailboxObstacle.FoldersNotAllRead:
                case MailboxObstacle.FoldersStayUnread:
                    return "Not all folders of " + name + " could be read" + reason;
                case MailboxObstacle.PublicFolders:
                    return name + " holds public folders. Outlook reads them from their server, so the index does not hold their mail.";
                default:
                    throw new ArgumentOutOfRangeException(nameof(obstacle));
            }
        }
    }
}
