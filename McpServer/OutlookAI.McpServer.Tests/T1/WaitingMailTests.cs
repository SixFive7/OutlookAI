// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Outbox and Drafts as a search reads them (question 260): whole, and from their table alone.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class WaitingMailTests
{
    private const string Store = "alice@example.com";
    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);
    private static readonly string Outbox = TestFolders.FolderEntryId(Store, "Outbox");
    private const string Categories = "urn:schemas-microsoft-com:office:office#Keywords";

    /// <summary>A page as Outlook's table gives it, by the columns the product asks for.</summary>
    private static List<ComMailBrief?> Page(params object?[][] rows) => PageOf(OutlookComSession.WholeSweptFolderKind, OutlookComSession.WaitingMailColumns, rows);

    /// <summary>The same from an Outlook that does not give one of them.</summary>
    private static List<ComMailBrief?> PageWithout(string column, params object?[][] rows) =>
        PageOf(OutlookComSession.WholeSweptFolderKind, OutlookComSession.WaitingMailColumns.Where(name => name != column).ToList(), rows);

    /// <param name="rows">With every column the product asks for, in its order; those not in <paramref name="columns"/> are left out.</param>
    private static List<ComMailBrief?> PageOf(string kind, IReadOnlyList<string> columns, params object?[][] rows) =>
        OutlookComSession.WaitingMailOf(TablePage(columns, rows), columns, kind, Store, "AA10", "Outbox", Outbox, "Outbox");

    private static Array TablePage(IReadOnlyList<string> columns, IReadOnlyList<object?[]> rows)
    {
        // Outlook's arrays do not have to start at 0.
        List<string> all = OutlookComSession.WaitingMailColumns.ToList();
        Array page = Array.CreateInstance(typeof(object), new[] { rows.Count, columns.Count }, new[] { 1, 1 });
        for (int r = 0; r < rows.Count; r++)
        {
            Assert.Equal(all.Count, rows[r].Length);
            for (int c = 0; c < columns.Count; c++)
            {
                page.SetValue(rows[r][all.IndexOf(columns[c])], r + 1, c + 1);
            }
        }

        return page;
    }

    /// <summary>
    /// A row in the order the columns are asked for: id, subject, class, size, last change, Sender's name and address, To, Cc, Bcc,
    /// attachments, From's name and address, the beginning of the text, the categories, the place, the to-do title, the
    /// conversation's ID and when it was made.
    /// </summary>
    private static object?[] Waiting(
        string? id, string? text = "See you tomorrow.", object? attachments = null, string subject = "Offer", object? to = null, object? from = null,
        object? categories = null, object? conversation = null) => new[]
    {
        id, subject, "IPM.Note", 1234, Noon, "Alice", Store, to ?? "Bob; carol@example.com", "", "dave@example.com", attachments ?? false,
        from ?? "Alice", Store, text, categories, null, null, conversation, Noon.AddHours(-1),
    };

    private static (bool Recipients, bool Attachments, bool Others) Whole(ComMailBrief? mail) =>
        (mail!.SearchFields!.RecipientsComplete, mail.SearchFields.AttachmentsComplete, mail.SearchFields.OthersComplete);

    private static bool MayMatch(ComMailBrief? mail, string? query = null, string? from = null, string? to = null) => FreshMerge.MayMatch(
        mail!, SearchWords.Parse(query, "query"), SearchIn.Everywhere, SearchWords.Parse(from, "from"), SearchWords.Parse(to, "to"));

    [Fact]
    public void AMailInTheOutbox_IsReadFromItsRow()
    {
        ComMailBrief mail = Assert.Single(Page(Waiting("AB01", from: "Office Desk", categories: new[] { "Travel", "Later" })))!;
        Assert.Equal(
            ("AB01", "Offer", "Alice", Store, "Outbox", "Outbox", 1234L),
            (mail.EntryId, mail.Subject, mail.SenderName, mail.SenderAddress, mail.FolderPath, mail.FolderName, mail.SizeBytes));
        Assert.Equal((OutlookComSession.WholeSweptFolderKind, Outbox, "AA10"), (mail.FolderKind, mail.FolderEntryId, mail.StoreId));
        Assert.Equal(Noon, mail.ReceivedTime);
        Assert.Equal((false, null), (mail.HasAttachments, mail.BodyTruncated));

        // Everyone it goes to can be searched for: names as they stand, and addresses where the name is one.
        static bool? To(ComMailBrief mail, string who) => FreshMerge.MatchesRecipient(mail, SearchWords.Parse(who, "to"));
        Assert.True(To(mail, "Bob"));
        Assert.True(To(mail, "carol@example.com"));
        Assert.True(To(mail, "dave@example.com"));
        Assert.False(To(mail, "erin@example.com"));
        Assert.True(FreshMerge.MatchesWords(mail, SearchWords.Parse("tomorrow", "query"), SearchIn.Everywhere));

        // And whoever it is sent for, and what the user filed it under.
        Assert.True(FreshMerge.MatchesSender(mail, SearchWords.Parse("desk", "from")));
        Assert.True(FreshMerge.MatchesWords(mail, SearchWords.Parse("travel later", "query"), SearchIn.Everywhere));
        Assert.Equal((true, true, true), Whole(mail));
    }

    /// <summary>
    /// The ID comes as bytes and is written as Outlook's own <c>ConversationID</c> is. An Outlook that gives no such column, or
    /// nothing in it, leaves it unknown and the mail otherwise as it is: a text that was read whole stays so.
    /// </summary>
    [Fact]
    public void TheConversationOfAWaitingMail_ComesFromItsRow_OrIsNotKnown()
    {
        byte[] id = { 0xAB, 0x01, 0xC0 };
        List<ComMailBrief?> mails = Page(Waiting("AB01", conversation: id), Waiting("AB02"), Waiting("AB03", conversation: Array.Empty<byte>()));
        Assert.Equal(new[] { "AB01C0", null, null }, mails.Select(m => m!.ConversationId));
        Assert.All(mails, m => Assert.Equal((Noon.AddHours(-1), null), (m!.CreatedTime, m.BodyTruncated)));

        ComMailBrief mail = Assert.Single(PageWithout(OutlookComSession.WaitingMailConversation, Waiting("AB04", conversation: id)))!;
        Assert.Equal((null, Noon.AddHours(-1), "See you tomorrow."), (mail.ConversationId, mail.CreatedTime, mail.Body));
    }

    [Fact]
    public void WhatARowDoesNotHoldWhole_CountsAsCut()
    {
        string cut = new('x', OutlookComSession.TableTextLimit);
        List<ComMailBrief?> mails = Page(Waiting("AB01", cut), Waiting("AB03", null), Waiting(null), Waiting("AB04", cut[1..]));
        Assert.Equal(new bool?[] { true, true, null }, mails.OfType<ComMailBrief>().Select(m => m.BodyTruncated));

        // A row without an id cannot be a mail to find, and is counted as one that was not read.
        Assert.Null(mails[2]);

        // An empty text can stand in the mail's HTML alone.
        Assert.True(Assert.Single(Page(Waiting("AB08", string.Empty)))!.BodyTruncated);

        // An Outlook that does not give the text: every mail's text is unknown. Nor the subject, or the categories: they are.
        Assert.True(Assert.Single(PageWithout(OutlookComSession.WaitingMailText, Waiting("AB05")))!.BodyTruncated);
        Assert.Equal((true, true, false), Whole(Assert.Single(PageWithout("Subject", Waiting("AB05")))));
        Assert.Equal((true, true, false), Whole(Assert.Single(PageWithout(Categories, Waiting("AB05")))));

        // Each of these was cut, or is not in the table: a long subject, a long list of names, the names of attachments.
        Assert.Equal((true, true, false), Whole(Assert.Single(Page(Waiting("AB06", subject: cut)))));
        Assert.Equal((false, true, true), Whole(Assert.Single(Page(Waiting("AB07", to: cut)))));
        Assert.Equal((true, false, true), Whole(Assert.Single(Page(Waiting("AB02", attachments: true)))));
    }

    private static (OutlookComSession.SweepOutcome Outcome, List<ComMailBrief> Mails) Read(StandInFolder folder)
    {
        List<ComMailBrief> mails = new() { FromAnotherFolder };
        OutlookComSession.SweepOutcome outcome = OutlookComSession.ReadWaitingMail(
            folder, OutlookComSession.WholeSweptFolderKind, Store, "AA10", Outbox, "Outbox", mails, new OutlookComSession.SweepTally(timeBudgetMs: 0), out int unreadable);
        Assert.Equal(0, unreadable);
        Assert.Same(FromAnotherFolder, mails[0]);
        return (outcome, mails.Skip(1).ToList());
    }

    private static readonly ComMailBrief FromAnotherFolder = Page(Waiting("AA99"))[0]!;

    /// <summary>
    /// The product asks for the text in the way Outlook gives it, which is not by the name "Body" (the live test's finding), and a
    /// text that Outlook cut off is known for one.
    /// </summary>
    [Fact]
    public void TheListOfTheOutbox_GivesTheBeginningOfEachText_AndACutOneIsKnownForOne()
    {
        string text = string.Concat(Enumerable.Range(100, 100).Select(i => i + " "));
        (OutlookComSession.SweepOutcome outcome, List<ComMailBrief> mails) = Read(new StandInFolder(
            refuses: null, atOnce: false, Waiting("AB01", text), Waiting("AB02", text[..255]), Waiting("AB03", text[..254])));

        Assert.Equal(OutlookComSession.SweepOutcome.Complete, outcome);
        Assert.Equal(new[] { text[..255], text[..255], text[..254] }, mails.Select(m => m.Body));
        Assert.Equal(new bool?[] { true, true, null }, mails.Select(m => m.BodyTruncated));
    }

    /// <summary>
    /// A column that Outlook refuses, when it is asked for or only with the rows, costs what it says and not the folder: each mail
    /// is there, once, and what is not known of it reads as not known.
    /// </summary>
    [Theory]
    [InlineData(OutlookComSession.WaitingMailText, true)]
    [InlineData(OutlookComSession.WaitingMailText, false)]
    [InlineData(OutlookComSession.WaitingMailConversation, true)]
    [InlineData(OutlookComSession.WaitingMailConversation, false)]
    [InlineData(Categories, false)]
    public void AColumnThatOutlookRefuses_CostsNoMail(string column, bool atOnce)
    {
        byte[] id = { 0xAB, 0x01, 0xC0 };
        object?[][] rows = Enumerable.Range(0, 150).Select(i => Waiting("AC" + i.ToString("X2"), conversation: id)).ToArray();
        (OutlookComSession.SweepOutcome outcome, List<ComMailBrief> mails) = Read(new StandInFolder(column, atOnce, rows));

        Assert.Equal(OutlookComSession.SweepOutcome.Complete, outcome);
        Assert.Equal(rows.Select(row => row[0]), mails.Select(m => m.EntryId));
        bool noText = column == OutlookComSession.WaitingMailText;
        Assert.All(mails, m => Assert.Equal(
            ("Offer", "Alice", noText ? null : "See you tomorrow.", noText ? true : (bool?)null, column == OutlookComSession.WaitingMailConversation ? null : "AB01C0"),
            (m.Subject, m.SenderName, m.Body, m.BodyTruncated, m.ConversationId)));
        Assert.All(mails, m => Assert.Equal((true, true, column != Categories), Whole(m)));
    }

    /// <summary>Without the ids there are no mails, and a folder that fails for another reason was not read: neither passes for an empty one.</summary>
    [Fact]
    public void AListThatOutlookDoesNotGive_IsAFolderThatWasNotRead()
    {
        Assert.Equal(OutlookComSession.SweepOutcome.Failed, Read(new StandInFolder("EntryID", atOnce: false, Waiting("AB01"))).Outcome);
        (OutlookComSession.SweepOutcome outcome, List<ComMailBrief> mails) = Read(new StandInFolder(refuses: "all of them together", atOnce: false, Waiting("AB01")));
        Assert.Equal((OutlookComSession.SweepOutcome.Failed, 0), (outcome, mails.Count));
    }

    /// <summary>
    /// The names of the people are in the table and their addresses are not, and any word can stand in an address. So no search
    /// of everything or of the people is told that the mail is no match.
    /// </summary>
    [Fact]
    public void AMailInTheOutbox_IsInDoubt_WhereItsPeopleAreKnownByNameAlone()
    {
        ComMailBrief? mail = Assert.Single(Page(Waiting("AB01")));
        foreach (string asked in new[] { "erin@example.com", "example.org", "Erin" })
        {
            Assert.True(MayMatch(mail, to: asked), asked);
            Assert.True(MayMatch(mail, query: asked), asked);
            Assert.False(MayMatch(mail, from: asked), asked); // Whoever sends it is known by the address too.
        }

        // Everyone it goes to is known by an address.
        ComMailBrief? known = Assert.Single(Page(Waiting("AB02", to: "carol@example.com")));
        Assert.False(MayMatch(known, to: "erin@example.com"));
        Assert.False(MayMatch(known, query: "Erin"));
    }

    [Fact]
    public void AFolderReadWhole_CountsByWhatWasRead_AnEmptyOneToo_AndNotOneThatWasNotReadToItsEnd()
    {
        foreach (string kind in new[] { OutlookComSession.WholeSweptFolderKind, OutlookComSession.DraftsFolderKind })
        {
            List<ComMailBrief> waiting = PageOf(kind, OutlookComSession.WaitingMailColumns, Waiting("AB01"), Waiting("AB02"), Waiting("AB03")).Select(m => m!).ToList();
            NewMailRead Read(IReadOnlyList<ComMailBrief> mails, params string[] whole) =>
                NewMailRead.Of(new ComSweepResult(mails, 1, 0, foldersReadWhole: whole), _ => Noon.AddDays(5));
            NewMailRead read = Read(waiting, Outbox);
            Assert.Equal(3, read.CountReadWhole(Outbox));
            Assert.Null(read.CountReadWhole(TestFolders.FolderEntryId(Store, "Inbox")));
            Assert.True(read.HasRead("ab02"));
            Assert.Equal(0, Read(Array.Empty<ComMailBrief>(), Outbox).CountReadWhole(Outbox));

            // It stopped at its limit, when its time was up or at a row without an id, so there can be more: the folder goes by the index then.
            Assert.Null(Read(waiting).CountReadWhole(Outbox));
        }
    }

    /// <summary>
    /// A folder whose table does as Outlook's was seen to do (2026-12-29): it takes the column "Body" and refuses every row for it,
    /// and cuts a text off at 255 characters. Public, and so are its parts, because the product binds to them late.
    /// </summary>
    public sealed class StandInFolder
    {
        private readonly string? _refuses;
        private readonly bool _atOnce;
        private readonly object?[][] _rows;

        /// <summary>A folder with these rows, that refuses one column: when it is asked for, or when the rows are.</summary>
        public StandInFolder(string? refuses, bool atOnce, params object?[][] rows)
        {
            _refuses = refuses;
            _atOnce = atOnce;
            _rows = rows;
        }

        /// <summary>Its name.</summary>
        public string Name => "Outbox";

        /// <summary>A table of its own at every call.</summary>
        public object GetTable() => new StandInTable(this);

        /// <summary>The table.</summary>
        public sealed class StandInTable
        {
            private readonly StandInFolder _folder;
            private readonly List<string> _columns = new() { "EntryID", "Subject" };
            private int _given;

            internal StandInTable(StandInFolder folder) => _folder = folder;

            /// <summary>Its columns.</summary>
            public object Columns => new StandInColumns(this);

            /// <summary>Whether every row was given.</summary>
            public bool EndOfTable => _given == _folder._rows.Length;

            /// <summary>Takes any order: the rows stand in it.</summary>
            public void Sort(string property, bool descending) => Assert.True(descending, property);

            /// <summary>The next rows, unless one of the columns is refused.</summary>
            public object GetArray(int rows)
            {
                bool all = _columns.Count > 2 && _folder._refuses == "all of them together";
                if (all || _columns.Contains("Body") || (_folder._refuses != null && _columns.Contains(_folder._refuses)))
                {
                    throw new ArgumentException("Outlook refuses the rows.");
                }

                List<string> known = _columns.Where(OutlookComSession.WaitingMailColumns.Contains).ToList();
                List<object?[]> next = _folder._rows.Skip(_given).Take(rows).Select(row => row.Select(Cut).ToArray()).ToList();
                _given += next.Count;
                return TablePage(known, next);
            }

            private static object? Cut(object? value) => value is string { Length: > 255 } text ? text[..255] : value;

            internal void Add(string name)
            {
                if (_folder._atOnce && name == _folder._refuses)
                {
                    throw new ArgumentException("Outlook refuses the column.");
                }

                _columns.Add(name);
            }

            internal void RemoveAll() => _columns.Clear();
        }

        /// <summary>The table's columns.</summary>
        public sealed class StandInColumns
        {
            private readonly StandInTable _table;

            internal StandInColumns(StandInTable table) => _table = table;

            /// <summary>Leaves the table without columns.</summary>
            public void RemoveAll() => _table.RemoveAll();

            /// <summary>One more column at the end, handed back as Outlook does.</summary>
            public object Add(string name)
            {
                _table.Add(name);
                return new object();
            }
        }
    }
}
