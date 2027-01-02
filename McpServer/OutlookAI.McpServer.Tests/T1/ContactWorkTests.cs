// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.StandInContacts;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the contact operations do with Outlook, over stand-ins of it (<see cref="StandInContacts"/>).</summary>
[Trait("TimeZone", "Machine")]
public sealed class ContactWorkTests
{
    private const string Mapi = "http://schemas.microsoft.com/mapi/";

    private static OutlookComSession.ContactWork Work(Outlook outlook, params string[] delivered)
    {
        return new OutlookComSession.ContactWork(outlook, outlook, (id, _) => delivered.Contains(id));
    }

    /// <summary>One data file with two contacts folders, one Outlook hides, a mail folder and Deleted Items.</summary>
    private static Outlook OneMailbox(params Folder?[] more)
    {
        return new Outlook(new Mailbox("M1", 3, new Folder?[]
        {
            new("F1", "Contacts"), new("F2", "Clients"), new("FH", "Cache") { Hidden = true }, new("FM", "Inbox", "IPF.Note"),
            new("FD", "Deleted Items", "IPF.Note"),
        }.Concat(more).ToArray()));
    }

    private static Dictionary<string, string> Values(params (string Name, string Value)[] values) => values.ToDictionary(v => v.Name, v => v.Value);

    // ------------------------------------------------------------------ folders

    private static ComContactFolders List(Mailbox[] mailboxes, string? storeId = null, int? mode = 700, int[]? keptEntryOf = null, params string[] delivered)
    {
        List<ComStoreDetail> entries = mailboxes.Select(m => new ComStoreDetail(m.DisplayName, m.StoreID, m.ExchangeStoreType, m.StoreID != "online")).ToList();
        entries.Add(new ComStoreDetail("store 9", string.Empty, null, null, openFailure: "COMException 0x80040111"));
        return Work(new Outlook(mailboxes), delivered).ListFolders(
            entries, mailboxes.Append<Mailbox?>(null).ToArray(), keptEntryOf ?? entries.Select(_ => -1).ToArray(), mode, storeId);
    }

    [Fact]
    public void TheList_IsEveryContactsFolderAnywhere_WithoutHiddenOnesSearchFoldersAndDeletedItems()
    {
        Mailbox mailbox = new(
            "M1", 3,
            new Folder("F1", "Contacts", "IPF.Contact", new Folder("F2", "Old", "IPF.Contact.Custom"), new Folder("H1", "Cache", "IPF.Contact", new Folder("H2", "Below")) { Hidden = true }),
            new Folder("N1", "Inbox", "IPF.Note", new Folder("F3", "Clients")),
            new Folder("S1", "Found", "IPF.Contact", new Folder("S2", "Below")) { IsSearch = true },
            new Folder("O1", "Other", "IPF.ContactLike"), new Folder("O2", "Plain", null),
            new Folder("D1", "Deleted Items", "IPF.Note", new Folder("D2", "Contacts")));
        ComContactFolders list = List(new[] { mailbox }, "m1");

        Assert.Equal(new[] { ("F1", "Contacts"), ("F2", "Contacts/Old"), ("F3", "Inbox/Clients") }, list.Folders.Select(f => (f.EntryId, f.Path)));
        Assert.All(list.Folders, f => Assert.Equal(("M1", "M1 mailbox", false, false, 3L), (f.StoreEntryId, f.StoreDisplayName, f.Shared, f.Hidden, f.Items)));
        Assert.Empty(list.NotRead);
    }

    [Fact]
    public void WhatDoesNotOpen_IsNamed_AndTheRestIsListed()
    {
        Mailbox broken = new("M1", 3, new Folder("N1", "Inbox", "IPF.Note", null, new Folder("F1", "Contacts")));
        Mailbox noId = new("M2", 3, new Folder(null!, "Nameless"), new Folder("F2", "Contacts"));
        ComContactFolders list = List(new[] { broken, noId, new Mailbox("public", 2, new Folder("P1", "Contacts")), new Mailbox("online", 1, new Folder("O1", "Contacts")) }, mode: 100);

        Assert.Equal(new[] { "F1", "F2" }, list.Folders.Select(f => f.EntryId));
        Assert.Equal(
            new (string?, string?)[] { ("M1 mailbox", "Inbox"), ("M2 mailbox", "Nameless"), ("public mailbox", null), ("online mailbox", null), ("store 9", null) },
            list.NotRead.Select(n => (n.StoreDisplayName, n.FolderPath)));
        Assert.Contains("0x80004005", list.NotRead[0].Reason, StringComparison.Ordinal);
        Assert.Contains("only when their folder is given by id", list.NotRead[2].Reason, StringComparison.Ordinal);
        Assert.Contains("no connection", list.NotRead[3].Reason, StringComparison.Ordinal);
        Assert.Contains("log on", list.NotRead[4].Reason, StringComparison.Ordinal);

        ComNotRead unknown = Assert.Single(List(new[] { broken }, "M7").NotRead);
        Assert.Contains("no mailbox open with this id", unknown.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void AMailboxShownTwice_IsListedOnce_AndSharedIsWhatIsNotTheUsersOwn()
    {
        Mailbox[] mailboxes = new[] { ("own", 0), ("view", 0), ("delegate", 1), ("account", 4), ("other", 4), ("file", 3) }
            .Select(m => new Mailbox(m.Item1, m.Item2, new Folder("F-" + m.Item1, "Contacts"), new Folder("D-" + m.Item1, "Deleted Items", "IPF.Note")))
            .ToArray();
        ComContactFolders list = List(mailboxes, null, 700, new[] { -1, 0, -1, -1, -1, -1, -1 }, "account");

        Assert.Equal(
            new[] { ("own", false), ("delegate", true), ("account", false), ("other", true), ("file", false) }, list.Folders.Select(f => (f.StoreEntryId!, f.Shared)));
    }

    [Fact]
    public void AMailboxThatDoesNotNameItsDeletedItems_IsListedWithAWarning()
    {
        Mailbox mailbox = new("M1", 3, new Folder("F1", "Contacts"));
        mailbox.PropertyAccessor.Values.Clear();
        ComContactFolders list = List(new[] { mailbox }, "M1");
        Assert.Single(list.Folders);
        Assert.Contains("Deleted Items", Assert.Single(list.NotRead).Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderGivenById_IsDescribed_OrSaysWhatItIsNot()
    {
        OutlookComSession.ContactWork work = Work(OneMailbox(new Folder("N1", "Mail", "IPF.Note", new Folder("F9", "Deep")), new Folder("X1", string.Empty) { IsNoFolder = true }, new Folder("X2", "Broken") { Fails = true }));

        ComContactFolder deep = work.DescribeFolder("F9", out string? error)!;
        Assert.Null(error);
        Assert.Equal(("F9", "Mail/Deep", "M1", "M1 mailbox", false, false), (deep.EntryId, deep.Path, deep.StoreEntryId, deep.StoreDisplayName, deep.Shared, deep.Hidden));
        Assert.True(work.DescribeFolder("FH", out _)!.Hidden);

        foreach ((string id, string refusal) in new[] { ("FM", "NotAContactsFolder"), ("X1", "FolderNotFound"), ("F404", "FolderNotFound"), ("X2", "COMException 0x80004005") })
        {
            Assert.Null(work.DescribeFolder(id, out error));
            Assert.Equal(refusal, error);
        }
    }

    [Fact]
    public void AFolderMadeUnderAContactsFolder_IsForContacts_AndUnderAHiddenOneNoneIsMade()
    {
        Folder contacts = new("F1", "Contacts");
        Assert.Equal(6, OutlookComSession.ChildFolderType(contacts, 0));
        Assert.Equal(10, OutlookComSession.ChildFolderType(contacts, 2));
        Assert.Null(OutlookComSession.ChildFolderType(new Folder("F1", "Cache") { Hidden = true }, 2));
        Assert.Null(OutlookComSession.ChildFolderType(new Folder("F1", "Found") { IsSearch = true }, 2));
        Assert.Null(OutlookComSession.ChildFolderType(contacts, 1));
        Assert.Null(OutlookComSession.ChildFolderType(contacts, null));
    }

    // ------------------------------------------------------------------ rows

    [Fact]
    public void ARowOfTheFolder_IsAContactOrAGroup_WithItsFilledFields()
    {
        Dictionary<string, object?>[] rows =
        {
            new() { ["EntryID"] = "C1", ["MessageClass"] = "IPM.Contact", ["FullName"] = "Jane Doe", ["CompanyName"] = string.Empty, ["Email1Address"] = "jane@example.com", ["MobileTelephoneNumber"] = "+1 212 555 0123" },
            new() { ["EntryID"] = "T1", ["MessageClass"] = "IPM.Task", ["FullName"] = "No contact" },
            new() { ["EntryID"] = "C2", ["MessageClass"] = "IPM.Contact.Custom", ["Email1Address"] = "/o=Org/cn=Tom", [Ordinary1] = "tom@example.com" },
            new() { ["EntryID"] = "C3", ["MessageClass"] = "IPM.Contact", ["Email1Address"] = "/o=Org/cn=Ann", [Ordinary1] = "Ann" },
            new() { ["EntryID"] = "G1", ["MessageClass"] = "IPM.DistList", ["FullName"] = "Team", [Mapi + "id/{00062004-0000-0000-C000-000000000046}/8053001F"] = "Team" },
        };
        DateTime changed = new(2026, 1, 2, 3, 4, 5, 678);
        Table table = new(rows.Length, (r, c) => c == LastChange ? changed : rows[r].GetValueOrDefault(c));
        ComContactRows read = Work(OneMailbox(new Folder("F9", "Deep") { Rows = table })).ReadRows("F9", null, 0);

        Assert.Equal(new[] { ("C1", false), ("C2", false), ("C3", false), ("G1", true) }, read.Rows.Select(r => (r.EntryId, r.IsGroup)));
        Assert.Equal(
            new[] { ("Email1Address", "jane@example.com"), ("FullName", "Jane Doe"), ("MobileTelephoneNumber", "+1 212 555 0123") },
            read.Rows[0].Values.Select(v => (v.Key, v.Value)).Order());
        Assert.Equal(("Email1Address", "tom@example.com"), Assert.Single(read.Rows[1].Values.Select(v => (v.Key, v.Value))));
        Assert.Equal("/o=Org/cn=Ann", Assert.Single(read.Rows[2].Values).Value);
        Assert.Equal(("DLName", "Team"), Assert.Single(read.Rows[3].Values.Select(v => (v.Key, v.Value))));
        Assert.All(read.Rows, r => Assert.Equal((changed, DateTimeKind.Utc), (r.ModifiedUtc!.Value, r.ModifiedUtc.Value.Kind)));
        Assert.Null(read.NextSkipRows);

        // Every field a list shows is a column, and no name of one is taken for another.
        Assert.Equal(OutlookComSession.ContactWork.RowColumns.Length, OutlookComSession.ContactWork.RowColumns.Distinct().Count());
        Assert.All(ContactFields.All.Where(f => f.Listed && f.Name != ContactFields.GroupName), f => Assert.Contains(f.Name, OutlookComSession.ContactWork.RowColumns));
    }

    /// <summary>It is no contact anybody can name, and it is not nothing either.</summary>
    [Fact]
    public void ARowWithoutAnId_OrThatDoesNotSayWhatItIs_ComesWithNeither()
    {
        (string? Id, string? Kind)[] rows = { ("C1", "IPM.Contact"), (null, "IPM.Contact"), ("C3", null), (null, "IPM.Task"), (null, "IPM.DistList") };
        Table table = new(rows.Length, (r, c) => c switch { "EntryID" => rows[r].Id, "MessageClass" => rows[r].Kind, LastChange => Noon, _ => "text" });
        IReadOnlyList<ComContactRow> read = Work(OneMailbox(new Folder("F9", "Deep") { Rows = table })).ReadRows("F9", null, 0).Rows;
        Assert.Equal(new[] { "C1", string.Empty, string.Empty, string.Empty }, read.Select(r => r.EntryId));
        Assert.All(read.Skip(1), r => Assert.Empty(r.Values));
    }

    [Fact]
    public void APageEndsBySize_AndTheNextOneGoesOnWhereItEnded()
    {
        string text = new('\u4E00', OutlookComSession.TableTextLimit);
        Table table = new(3_000, (r, c) => c switch
        {
            "EntryID" => "C" + r,
            "MessageClass" => r % 2 == 0 ? "IPM.Contact" : "IPM.Note",
            LastChange => Noon,
            _ => text,
        });
        OutlookComSession.ContactWork work = Work(OneMailbox(new Folder("F9", "Deep") { Rows = table }));

        List<string> all = new();
        int pages = 0;
        for (int? skip = 0; skip != null; pages++)
        {
            ComContactRows page = work.ReadRows("F9", null, skip.Value);
            Assert.True(JsonSerializer.SerializeToUtf8Bytes(page, ComHostProtocol.Json).Length < ComHostProtocol.MaxFrameBytes);
            Assert.True(page.NextSkipRows == null || page.NextSkipRows > skip);
            all.AddRange(page.Rows.Select(r => r.EntryId));
            skip = page.NextSkipRows;
        }

        Assert.Equal(Enumerable.Range(0, 1_500).Select(i => "C" + (2 * i)), all);
        Assert.InRange(pages, 2, 10);
    }

    /// <summary>
    /// Two searches, or two lists of contacts, read the same folder in turns. Each goes on in a table of its own: one that began at
    /// the top again at every turn would read its rows over and over, and in a large folder it would never come to the end.
    /// </summary>
    [Fact]
    public void ReadersThatTakeTurns_EachReadEveryRowOnce()
    {
        const int Rows = 1_000;
        int given = 0;
        Table table = new(Rows, (r, _) =>
        {
            given++;
            return "C" + r;
        });
        Outlook outlook = OneMailbox(new Folder("F8", "One") { Rows = table }, new Folder("F9", "Other") { Rows = table });
        OutlookComSession.FolderTable folders = new();
        List<(string Folder, int? Next, List<string> Read)> readers = new() { ("F9", 0, new()), ("F9", 0, new()), ("F8", 0, new()) };

        // Each row counts as a megabyte, so that a page ends after one block of the table.
        for (int turns = 0; readers.Any(r => r.Next != null); turns++)
        {
            Assert.InRange(turns, 0, 10);
            for (int i = 0; i < readers.Count; i++)
            {
                if (readers[i].Next is int skip)
                {
                    (List<string> rows, int? next) = folders.Read(
                        outlook, readers[i].Folder, null, new[] { "EntryID", "Subject", "To", "CC" }, skip,
                        block => Enumerable.Range(0, block.GetLength(0)).Select(r => (string)block.GetValue(r, 0)!).ToList(), _ => 1024L * 1024);
                    readers[i].Read.AddRange(rows);
                    readers[i] = (readers[i].Folder, next, readers[i].Read);
                }
            }
        }

        Assert.All(readers, r => Assert.Equal(Enumerable.Range(0, Rows).Select(n => "C" + n), r.Read));
        Assert.Equal(readers.Count * Rows * 4, given);
    }

    /// <summary>A reading that its caller gave up leaves its table open, at a row where the next reading comes by.</summary>
    [Fact]
    public void AReading_GoesOnInItsOwnTable_AndNotInOneThatWasLeftAtTheSameRow()
    {
        Table Of(int first) => new(1_000, (r, _) => "C" + (first + r));
        Folder folder = new("F9", "Deep") { Rows = Of(1) };
        Outlook outlook = OneMailbox(folder);
        OutlookComSession.FolderTable folders = new();
        (List<string> Rows, int? Next) Page(int skip) => folders.Read(
            outlook, "F9", null, new[] { "EntryID", "Subject", "To", "CC" }, skip,
            block => Enumerable.Range(0, block.GetLength(0)).Select(r => (string)block.GetValue(r, 0)!).ToList(), _ => 1024L * 1024);
        Assert.NotNull(Page(0).Next);

        // A contact comes in at the top. The table that was left stands behind it, one row further on.
        folder.Rows = Of(0);
        List<string> read = new();
        for (int? skip = 0; skip != null;)
        {
            (List<string> rows, skip) = Page(skip.Value);
            read.AddRange(rows);
        }

        Assert.Equal(Enumerable.Range(0, 1_000).Select(n => "C" + n), read);
    }

    [Fact]
    public void TheLongestRow_TakesNoMoreThanIsCounted()
    {
        string text = new('\u4E00', OutlookComSession.TableTextLimit);
        ComContactRow longest = new(
            text, false, DateTime.SpecifyKind(DateTime.MaxValue, DateTimeKind.Utc), ContactFields.All.Where(f => f.Listed).ToDictionary(f => f.Name, _ => text));
        int sent = JsonSerializer.SerializeToUtf8Bytes(longest, ComHostProtocol.Json).Length + 1;
        long counted = OutlookComSession.ContactWork.EncodedRowByteCeiling(longest);
        Assert.True(sent <= counted, sent + " bytes sent, " + counted + " counted");
    }

    // ------------------------------------------------------------------ one contact

    [Fact]
    public void AContact_IsReadWhole_AndAFieldOutlookRefusesIsNamed()
    {
        Outlook outlook = OneMailbox();
        Part photo = new() { FileName = "ContactPicture.jpg", Size = 9 };
        photo.PropertyAccessor.Values[IsPhoto] = true;
        Contact contact = outlook.Put(
            new Contact("C1")
            {
                FullName = "Jane Doe", Email1Address = "/o=Org/cn=Jane", Birthday = new DateTime(1980, 2, 29), Gender = 1, Journal = true, Body = "Notes\r\n", ReminderSet = true,
                Attachments = new ListOf<Part>(new Part { FileName = "Card.pdf" }, photo),
                UserProperties = new ListOf<Part>(new Part { Name = "Colour", Value = "Blue" }, new Part { Name = "Empty", Value = string.Empty }),
            },
            "F2");
        contact.PropertyAccessor.Values[Ordinary1] = "jane@example.com";
        contact.PropertyAccessor.Values["urn:schemas-microsoft-com:office:office#Keywords"] = new object[] { "Work", "Friends, old" };
        contact.PropertyAccessor.Values[Mapi + "id/{00062008-0000-0000-C000-000000000046}/85020040"] = new DateTime(2026, 5, 6, 7, 8, 9);

        ComContact read = Work(outlook).Read("C1", null, out string? error)!;
        Assert.Null(error);
        Assert.Equal(("C1", false, Noon, "Clients", 2), (read.EntryId, read.IsGroup, read.ModifiedUtc, read.Folder!.Path, read.PhotoIndex));
        Assert.Equal(
            Values(
                ("FullName", "Jane Doe"), ("Email1Address", "jane@example.com"), ("Birthday", "1980-02-29"), ("Gender", "female"), ("Journal", "true"),
                ("Body", "Notes"), ("Categories", "Work\nFriends, old"), ("ReminderTime", "2026-05-06T07:08:09Z")),
            read.Values);
        Assert.Equal(new[] { (1, "Card.pdf"), (2, "ContactPicture.jpg") }, read.Attachments.Select(a => (a.Index, a.FileName!)));
        Assert.Equal(("Colour", "Blue"), Assert.Single(read.OwnFields!.Select(o => (o.Key, o.Value))));

        // The stand-in has these besides, empty; every other field was asked for under its own name, and refused.
        string[] empty = { "FirstName", "Anniversary", "Email1DisplayName", "Email2DisplayName", "Email3DisplayName", "MobileTelephoneNumber", "Children", "Companies" };
        Assert.Equal(ContactFields.All.Where(f => f.OnContact).Select(f => f.Name).Except(read.Values.Keys).Except(empty), read.Unread);
        Assert.Empty(contact.Written);
        Assert.Null(read.FormattedNotes);
        Assert.Equal((true, false), (read.Folder.ForContacts, read.Folder.DeletedItems));

        // Notes with a word in bold, and notes Outlook does not give with their formatting.
        contact.WithNotes(Encoding.ASCII.GetBytes(@"{\rtf1\ansi {\b Notes}}"));
        Assert.Equal(64, Work(outlook).Read("C1", null, out _)!.FormattedNotes!.Length);
        contact.WithNotes(null);
        Assert.Contains("RTFBody", Work(outlook).Read("C1", null, out _)!.Unread);

        // A reminder that was taken off leaves its time behind.
        contact.ReminderSet = false;
        Assert.DoesNotContain("ReminderTime", Work(outlook).Read("C1", null, out _)!.Values.Keys);
    }

    [Fact]
    public void AnOutlookThatGoesAwayWhileAContactIsRead_GivesNoHalfContact()
    {
        Outlook outlook = OneMailbox();
        outlook.Put(new Contact("C1") { FullName = "Jane Doe", Gone = true }, "F1");
        Assert.Equal(NoOutlook().HResult, Assert.Throws<COMException>(() => Work(outlook).Read("C1", null, out _)).HResult);
    }

    [Fact]
    public void AGroup_IsReadWithItsMembers_AndOneThatDoesNotReadMakesTheListUnread()
    {
        Outlook outlook = OneMailbox();
        Contact group = outlook.Put(new Contact("G1") { Class = 69, DLName = "Team" }, "F1");
        Part colleague = new() { Name = "Tom", Address = "/o=Org/cn=Tom" };
        colleague.PropertyAccessor.Values[Mapi + "proptag/0x39FE001F"] = "tom@example.com";
        group.Members.AddRange(new[] { new Part { Name = "Jane Doe", Address = "jane@example.com" }, colleague, new Part { Name = "ANN@example.com", Address = "ann@example.com" }, new Part { Name = "Board" } });

        ComContact read = Work(outlook).Read("G1", null, out _)!;
        Assert.True(read.IsGroup);
        Assert.Equal(("Team", "Jane Doe <jane@example.com>\nTom <tom@example.com>\nann@example.com\nBoard"), (read.Values["DLName"], read.Values["Members"]));
        Assert.DoesNotContain("FullName", read.Unread);

        group.Members.Add(new Part());
        read = Work(outlook).Read("G1", null, out _)!;
        Assert.Contains("Members", read.Unread);
        Assert.DoesNotContain("Members", read.Values.Keys);
    }

    [Fact]
    public void AnythingElse_IsNoContact()
    {
        Outlook outlook = OneMailbox();
        outlook.Put(new Contact("M1") { Class = 43 }, "FM");
        foreach ((string id, string refusal) in new[] { ("M1", "NotAContact"), ("C404", "ItemNotFound") })
        {
            Assert.Null(Work(outlook).Read(id, null, out string? error));
            Assert.Equal(refusal, error);
            Assert.Null(Work(outlook).Change(id, null, Noon, Values(("FullName", "Jane")), out error));
            Assert.Equal(refusal, error);
        }
    }

    /// <summary>An undo makes a contact that is gone again. One that only did not open now would then be there twice.</summary>
    [Theory]
    [InlineData(0x8004010F, true)]
    [InlineData(0x8004010A, true)]
    [InlineData(0x80040107, true)]
    [InlineData(0x80040201, true)]
    [InlineData(0x80004005, false)]
    [InlineData(0x80040115, false)]
    [InlineData(0x80070005, false)]
    [InlineData(0x8001010A, false)]
    public void AContactIsNotFound_OnlyWhenItsMailboxSaysSo(uint code, bool gone)
    {
        Outlook outlook = OneMailbox();
        outlook.Put(new Contact("C1"), "F1");
        outlook.OpensNothing = Marshal.GetExceptionForHR(unchecked((int)code), new IntPtr(-1));
        string? Error(Func<string?> call)
        {
            try
            {
                return call();
            }
            catch (Exception ex) when (ex == outlook.OpensNothing)
            {
                return "it is thrown on";
            }
        }

        string expected = gone ? "ItemNotFound" : "it is thrown on";
        Assert.Equal(expected, Error(() => Work(outlook).Read("C1", "M1", out string? error) == null ? error : null));
        Assert.DoesNotContain("ItemNotFound", gone ? string.Empty : Error(() => Work(outlook).Change("C1", "M1", Noon, Values(("FullName", "Jane")), out string? error) == null ? error : null) ?? string.Empty, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ writing

    /// <summary>Two times that do not read are not the same time, also when the caller had none.</summary>
    [Fact]
    public void AContactThatDoesNotSayWhenItWasLastChanged_IsNotWritten()
    {
        Outlook outlook = OneMailbox();
        Contact contact = outlook.Put(new Contact("C1"), "F1");
        contact.PropertyAccessor.Unreadable = LastChange;
        foreach (DateTime? expected in new DateTime?[] { null, Noon })
        {
            _ = Work(outlook).Change("C1", null, expected, Values(("FullName", "Jane")), out string? error);
            Assert.Equal(("LastChangeUnreadable", 0), (error, contact.Written.Count));
            _ = Work(outlook).Move("C1", null, expected, "F2", out _, out error);
            Assert.Equal(("LastChangeUnreadable", 0), (error, contact.Written.Count));
        }
    }

    /// <summary>What a window shows and does not say can be this contact, with edits that are not saved.</summary>
    [Fact]
    public void AWindowThatDoesNotSayWhatItShows_KeepsAContactFromBeingWritten()
    {
        Window[] windows =
        {
            new() { GivesNoItem = true }, new() { CurrentItem = new Contact("C1") { GivesNoId = true } },
        };
        foreach (Window? window in windows.Append(null))
        {
            Outlook outlook = OneMailbox();
            Contact contact = outlook.Put(new Contact("C1"), "F1");
            outlook.Inspectors = new ListOf<Window>(new Window { CurrentItem = new Contact("C2") { Saved = false } }, window);
            _ = Work(outlook).Change("C1", null, Noon, Values(("FullName", "Jane")), out string? error);
            Assert.Equal(("OpenWithUnsavedEdits", 0), (error, contact.Written.Count));
        }
    }

    [Fact]
    public void AChange_SetsInTheOrderOfTheFieldList_KeepsTheNameShownWithAnAddress_AndReadsBack()
    {
        string run = ContactCopyFilesTests.NewRun();
        Directory.CreateDirectory(run);
        File.WriteAllBytes(run + @"\0001.rtf", new byte[] { 1, 2 });
        Outlook outlook = OneMailbox();
        Contact contact = outlook.Put(new Contact("C1") { FirstName = "J", HasPicture = true }, "F1");

        ComContact changed = Work(outlook).Change(
            "C1", null, Noon,
            Values(
                ("Photo", @"C:\pictures\jane.png"), ("NotesFile", run + @"\0001.rtf"), ("Body", "One\nTwo"), ("Categories", "Work\nFriends, old"), ("Gender", "female"),
                ("Birthday", "1980-02-29"), ("Children", "Tom\nAnn"), ("Email1DisplayName", "Jane"), ("Email1Address", "jane@example.com"), ("FirstName", string.Empty),
                ("FullName", "Jane Doe"), ("Journal", "true")),
            out string? error)!;

        Assert.Null(error);
        Assert.Equal(
            new[]
            {
                "FullName", "FirstName", "Email1Address", "Email1DisplayName", "Birthday", "Children", "Gender", "Keywords", "Journal", "Body", "RTFBody",
                @"AddPicture C:\pictures\jane.png", "Save", "Email1DisplayName", "Save",
            },
            contact.Written);
        Assert.Equal(new byte[] { 1, 2 }, (byte[])contact.RTFBody!);
        Assert.Equal("Tom\nAnn", changed.Values["Children"]);
        Assert.Equal(("Jane Doe", "Work\nFriends, old", "One\nTwo", Noon.AddMinutes(2)), (changed.Values["FullName"], changed.Values["Categories"], changed.Values["Body"], changed.ModifiedUtc));
        Assert.DoesNotContain("FirstName", changed.Values.Keys);
        Assert.Equal("Jane", changed.Values["Email1DisplayName"]);

        // Emptied: the categories by their own name, because Outlook takes no empty list by the other, and the picture by its own call.
        contact.Written.Clear();
        Assert.NotNull(Work(outlook).Change("C1", null, changed.ModifiedUtc, Values(("Photo", string.Empty), ("Categories", string.Empty), ("Birthday", string.Empty)), out _));
        Assert.Equal(new[] { "Birthday", "Categories", "RemovePicture", "Save" }, contact.Written);
        Assert.Equal(new DateTime(4501, 1, 1), contact.Birthday);

        // An address that goes takes the name shown with it along.
        contact.Written.Clear();
        changed = Work(outlook).Change("C1", null, changed.ModifiedUtc!.Value.AddMinutes(1), Values(("Email1Address", string.Empty)), out _)!;
        Assert.Equal(new[] { "Email1Address", "Email1DisplayName", "Save" }, contact.Written);
        Assert.DoesNotContain("Email1DisplayName", changed.Values.Keys);
    }

    [Fact]
    public void AChangeThatMayNotBe_WritesNothing_AndSaysWhy()
    {
        void Refused(string expected, Contact contact, (string, string) value, string folder = "F1", bool open = false, DateTime? expectedChange = null)
        {
            Outlook outlook = OneMailbox();
            outlook.Put(contact, folder);
            if (open)
            {
                outlook.Inspectors = new ListOf<Window>(new Window { CurrentItem = new Contact("C2") { Saved = false } }, new Window { CurrentItem = contact });
            }

            Assert.Null(Work(outlook).Change("C1", null, expectedChange ?? Noon, Values(value), out string? error));
            Assert.Equal(expected, error);
            Assert.DoesNotContain("Save", contact.Written);
        }

        Refused("ChangedSince", new Contact("C1"), ("FullName", "Jane"), expectedChange: Noon.AddSeconds(-1));
        Refused("OpenWithUnsavedEdits", new Contact("C1") { Saved = false }, ("FullName", "Jane"), open: true);
        Refused("HiddenFolder", new Contact("C1"), ("FullName", "Jane"), "FH");
        foreach ((string name, string value) in new[]
        {
            ("Nickname2", "x"), ("fullname", "x"), ("DLName", "x"), ("Members", "jane@example.com"), ("IsMarkedAsTask", "true"), ("Birthday", "tomorrow"), ("NotesFile", @"C:\notes.rtf"),
        })
        {
            Refused("FieldRefused:" + name, new Contact("C1"), (name, value));
        }

        Refused("FieldRefused:Photo", new Contact("C1") { Class = 69 }, ("Photo", @"C:\pictures\jane.png"));
        Refused("FieldRefused:FullName (COMException 0x80004005)", new Contact("C1") { Refused = "FullName" }, ("FullName", "Jane"));
        Refused("COMException 0x80004005", new Contact("C1") { SaveFails = true }, ("FullName", "Jane"));
    }

    /// <summary>Outlook can give the item a window shows. What it took before the field it refused then stands in that window.</summary>
    [Fact]
    public void AFieldRefusedAfterAnother_IsToldToStandInTheOpenWindow_AndOnlyThere()
    {
        string? Refusal(bool open, params (string, string)[] values)
        {
            Outlook outlook = OneMailbox();
            Contact contact = outlook.Put(new Contact("C1") { Refused = "MobileTelephoneNumber" }, "F1");
            if (open)
            {
                outlook.Inspectors = new ListOf<Window>(new Window { CurrentItem = contact });
            }

            Assert.Null(Work(outlook).Change("C1", null, Noon, Values(values), out string? error));
            Assert.DoesNotContain("Save", contact.Written);
            return error;
        }

        const string refused = "MobileTelephoneNumber (COMException 0x80004005)";
        Assert.Equal("FieldRefusedInWindow:" + refused, Refusal(open: true, ("FullName", "Jane"), ("MobileTelephoneNumber", "1")));
        Assert.Equal("FieldRefused:" + refused, Refusal(open: false, ("FullName", "Jane"), ("MobileTelephoneNumber", "1")));
        Assert.Equal("FieldRefused:" + refused, Refusal(open: true, ("MobileTelephoneNumber", "1")));
    }

    [Fact]
    public void AContactThatIsOpenWithoutEdits_IsChanged_AndAThousandthOfASecondIsAChange()
    {
        Outlook outlook = OneMailbox();
        Contact contact = outlook.Put(new Contact("C1"), "F1");
        outlook.Inspectors = new ListOf<Window>(new Window { CurrentItem = contact });
        Assert.Null(Work(outlook).Change("C1", null, Noon.AddMilliseconds(1), Values(("FullName", "Jane")), out string? error));
        Assert.Equal("ChangedSince", error);
        Assert.NotNull(Work(outlook).Change("C1", null, Noon.AddTicks(4_000), Values(("FullName", "Jane")), out error));
        Assert.Null(error);
    }

    [Fact]
    public void AGroupsMembers_BecomeTheList_AndWhoStaysIsNotTouched()
    {
        Outlook outlook = OneMailbox();
        Contact group = outlook.Put(new Contact("G1") { Class = 69, DLName = "Team" }, "F1");
        Part jane = new() { Name = "Jane Doe", Address = "Jane@example.com" };
        group.Members.AddRange(new[] { new Part { Name = "Tom", Address = "tom@example.com" }, jane, new Part { Name = "Board" }, new Part { Name = "Ann", Address = "ann@example.com" } });

        ComContact changed = Work(outlook).Change(
            "G1", null, Noon, Values(("Members", "New One <new@example.com>\nBoard\njane@example.com\nnew@example.com")), out string? error)!;
        Assert.Null(error);
        Assert.Equal(new[] { "-ann@example.com", "-tom@example.com", "+new@example.com", "Save" }, group.Written);
        Assert.Same(jane, group.Members[0]);
        Assert.Equal("Jane Doe <Jane@example.com>\nBoard\nNew One <new@example.com>", changed.Values["Members"]);

        foreach (string nobody in new[] { "Just A Name", "nobody@example.com" })
        {
            group.Written.Clear();
            Assert.Null(Work(outlook).Change("G1", null, changed.ModifiedUtc, Values(("Members", changed.Values["Members"] + "\n" + nobody)), out error));
            Assert.Equal("FieldRefused:Members (ArgumentException)", error);
            Assert.Empty(group.Written);
        }
    }

    [Fact]
    public void ANewContact_IsMadeInTheFolderAndReadBack_AndAGroupWhenItIsGivenAGroupsName()
    {
        Outlook outlook = OneMailbox();
        NewItems items = outlook.GetFolderFromID("F2").Items;
        items.New = () =>
        {
            Contact made = new("N1");
            outlook.Keep(made);
            return made;
        };

        ComContact created = Work(outlook).Create("F2", Values(("FirstName", "Jane"), ("FullName", "Jane Doe")), out string? saved, out string? error)!;
        Assert.Equal((null, "N1", "N1", "Clients", false), (error, saved, created.EntryId, created.Folder!.Path, created.IsGroup));
        Assert.Equal(new[] { "FullName", "FirstName", "Save" }, items.Made!.Written);

        ComContact group = Work(outlook).Create("F2", Values(("Members", "jane@example.com"), ("DLName", "Team")), out _, out _)!;
        Assert.Equal((true, "Team", "jane@example.com"), (group.IsGroup, group.Values["DLName"], group.Values["Members"]));
    }

    [Fact]
    public void ANewContactThatFails_SaysHowFarItCame()
    {
        Outlook outlook = OneMailbox();
        NewItems items = outlook.GetFolderFromID("F2").Items;
        void Fails(string expected, string? expectedId, string folder, Func<Contact> made, string field = "FullName")
        {
            items.New = made;
            Assert.Null(Work(outlook).Create(folder, Values((field, "Jane")), out string? saved, out string? error));
            Assert.Equal((expected, expectedId), (error, saved));
        }

        Fails("FolderNotFound", null, "F404", () => new Contact("N1"));
        Fails("TargetNotAContactsFolder", null, "FM", () => new Contact("N1"));
        Fails("HiddenFolder", null, "FH", () => new Contact("N1"));
        Fails("FieldRefused:Subject", null, "F2", () => new Contact("N1"), "Subject");
        Fails("NotWritten:COMException 0x80004005", null, "F2", () => throw Failed());
        Fails("FieldRefused:FullName (COMException 0x80004005)", null, "F2", () => new Contact("N1") { Refused = "FullName" });
        Fails("COMException 0x80004005", null, "F2", () => new Contact("N1") { SaveFails = true });

        // Saved, and not to be found afterwards: it is there, so its id is given.
        Fails("WrittenUnreadable:ItemNotFound", "N1", "F2", () => new Contact("N1"));
    }

    // ------------------------------------------------------------------ moving, copying and making again

    [Fact]
    public void AMove_GivesTheContactInItsNewFolder_AndADeleteTakesTheDeletedItemsOfItsOwnMailbox()
    {
        Mailbox other = new("M2", 3, new Folder("B1", "Contacts"), new Folder("BD", "Deleted Items", "IPF.Note"));
        Outlook outlook = new(new Mailbox("M1", 3, new Folder("F1", "Contacts"), new Folder("FD", "Deleted Items", "IPF.Note")), other);
        outlook.Put(new Contact("C1") { FullName = "Jane Doe" }, "F1");

        ComContact moved = Work(outlook).Move("C1", null, Noon, "B1", out string? saved, out string? error)!;
        Assert.Equal((null, "C1 moved", "B1", "M2", "Jane Doe"), (error, moved.EntryId, moved.Folder!.EntryId, moved.Folder.StoreEntryId, moved.Values["FullName"]));

        // Never by a move: Outlook makes a mail of a contact that is moved there.
        Contact there = (Contact)outlook.GetItemFromID("C1 moved");
        Assert.Equal("C1 moved", saved);
        ComContact deleted = Work(outlook).Move("C1 moved", null, Noon, null, out saved, out error)!;
        Assert.Equal((null, "C1 moved", "BD", "Deleted Items"), (error, deleted.EntryId, deleted.Folder!.EntryId, deleted.Folder.Path));
        Assert.Equal((false, true, "C1 moved"), (deleted.Folder.ForContacts, deleted.Folder.DeletedItems, saved));
        Assert.Equal(new[] { "Delete" }, there.Written);

        // What is in Deleted Items would be deleted for good.
        Assert.Null(Work(outlook).Move("C1 moved", null, Noon, null, out saved, out error));
        Assert.Equal((null, "AlreadyInTargetFolder"), (saved, error));
        Assert.Equal(new[] { "Delete" }, there.Written);

        // And back, as an undo does it.
        Assert.Equal("F1", Work(outlook).Move(deleted.EntryId, null, Noon, "F1", out _, out _)!.Folder!.EntryId);
    }

    [Theory]
    [InlineData(40)]
    [InlineData(69)]
    public void ADeletedContact_IsReadBackWhereOutlookPutIt(int kind)
    {
        // Outlook can put what is deleted in somebody else's mailbox in the user's own Deleted Items, and gives it another id.
        Outlook Two(string into) => new(
            new Mailbox("M1", 0, new Folder("F1", "Contacts"), new Folder("FD", "Deleted Items", "IPF.Note")),
            new Mailbox("M2", 1, new Folder("B1", "Contacts"), new Folder("BD", "Deleted Items", "IPF.Note"), new Folder("BA", "Archive", "IPF.Note"))) { DeletesInto = into };
        foreach (string into in new[] { "FD", "BD" })
        {
            Outlook outlook = Two(into);
            outlook.Put(new Contact("C0") { FullName = "Jane Doe", Class = kind }, into);
            outlook.Put(new Contact("C1") { FullName = "Jane Doe", Class = kind }, "B1");
            ComContact deleted = Work(outlook).Move("C1", null, Noon, null, out string? saved, out string? error)!;
            Assert.Equal((null, "C1 deleted", "C1 deleted", into), (error, saved, deleted.EntryId, deleted.Folder!.EntryId));
        }

        Outlook elsewhere = Two("BA");
        elsewhere.Put(new Contact("C1") { Class = kind }, "B1");
        Assert.Null(Work(elsewhere).Move("C1", null, Noon, null, out string? unknown, out string? why));
        Assert.Null(unknown);
        Assert.StartsWith("WrittenUnreadable:", why, StringComparison.Ordinal);
    }

    [Fact]
    public void AMoveThatMayNotBe_MovesNothing()
    {
        Mailbox bare = new("M2", 3, new Folder("B1", "Contacts"));
        Mailbox silent = new("M3", 3, new Folder("S1", "Contacts"));
        silent.PropertyAccessor.Values.Clear();
        Outlook outlook = new(new Mailbox("M1", 3, new Folder("F1", "Contacts"), new Folder("FH", "Cache") { Hidden = true }, new Folder("FM", "Inbox", "IPF.Note")), bare, silent);
        foreach ((string from, string? to, DateTime expected, string refusal) in new (string, string?, DateTime, string)[]
        {
            ("F1", "F1", Noon, "AlreadyInTargetFolder"), ("F1", "FM", Noon, "TargetNotAContactsFolder"), ("F1", "FH", Noon, "HiddenFolder"), ("F1", "F404", Noon, "FolderNotFound"),
            ("B1", null, Noon, "NoDeletedItems"), ("S1", null, Noon, "DeletedItemsUnreadable"), ("F1", "B1", Noon.AddDays(1), "ChangedSince"), ("FH", "F1", Noon, "HiddenFolder"),
        })
        {
            Contact contact = outlook.Put(new Contact("C1"), from);
            Assert.Null(Work(outlook).Move("C1", null, expected, to, out string? saved, out string? error));
            Assert.Equal((null, refusal), (saved, error));
            Assert.Empty(contact.Written);
        }
    }

    /// <summary>What a move or a delete left behind when Outlook answered it with an error: the answer says where the contact was seen then.</summary>
    [Theory]
    [InlineData("F2", "it stays", "NotMoved:COMException 0x80004005", null)]
    [InlineData("F2", "it goes all the same", null, "F2")]
    [InlineData("F2", "it is gone", "COMException 0x80004005", null)]
    [InlineData("B1", "it stays", "NotMoved:COMException 0x80004005", null)]
    [InlineData("B1", "a copy comes there", "InBothMailboxes:COMException 0x80004005", null)]
    [InlineData("B1", "it is gone", "COMException 0x80004005", null)]
    [InlineData("B1", "nobody can say", "COMException 0x80004005", null)]
    [InlineData(null, "it stays", "NotMoved:COMException 0x80004005", null)]
    [InlineData(null, "it goes all the same", null, "FD")]
    public void AMoveOrADeleteThatFails_SaysWhereTheContactIs_AndIsNotDoneTwice(string? to, string what, string? expected, string? isIn)
    {
        Folder there = new("B1", "Contacts") { CountFails = what == "nobody can say" };
        Outlook outlook = new(
            new Mailbox("M1", 3, new Folder("F1", "Contacts"), new Folder("F2", "Suppliers"), new Folder("FD", "Deleted Items", "IPF.Note")),
            new Mailbox("M2", 3, there, new Folder("BD", "Deleted Items", "IPF.Note")));
        Contact contact = outlook.Put(new Contact("C1") { FullName = "Jane Doe" }, "F1");
        contact.LeavesBadly = _ =>
        {
            switch (what)
            {
                case "it goes all the same":
                    contact.Parent = outlook.GetFolderFromID(isIn!);
                    break;
                case "a copy comes there":
                    there.Held = 4;
                    break;
                case "it is gone":
                    outlook.Lose(contact);
                    break;
            }
        };

        ComContact? left = Work(outlook).Move("C1", null, Noon, to, out string? saved, out string? error);

        Assert.Equal((expected, isIn, isIn == null ? null : "C1"), (error, left?.Folder!.EntryId, saved));
        Assert.Single(contact.Written);
    }

    // ------------------------------------------------------------------ the days in the calendar

    private static readonly DateTime Born = new(1980, 4, 12);

    /// <summary>
    /// Two mailboxes, A and B, each with Contacts (A1, B1), a calendar (AC, BC) and Deleted Items (AD, BD), and a contact with a
    /// birthday and an anniversary in A1: from its first save, or set after it.
    /// </summary>
    private static Outlook TwoCalendars(bool later = false)
    {
        Mailbox Of(string name) => new(
            name, 3, new Folder(name + "1", "Contacts"), new Folder(name + "C", "Calendar", "IPF.Appointment"), new Folder(name + "D", "Deleted Items", "IPF.Note"));
        Outlook outlook = new(Of("A"), Of("B"));
        Contact contact = outlook.Put(new Contact("C1") { FullName = "Jane Doe" }, "A1");
        if (later)
        {
            contact.Save();
        }

        contact.Birthday = Born;
        contact.Anniversary = Born.AddYears(25);
        contact.Save();
        Assert.Equal(2, outlook.DaysIn("AC"));
        return outlook;
    }

    private static ComContact Moved(Outlook outlook, string id, string? to, bool withDays = false)
    {
        DateTime changed = DateTime.SpecifyKind((DateTime)((Contact)outlook.GetItemFromID(id)).PropertyAccessor.Values[LastChange], DateTimeKind.Utc);
        ComContact? moved = Work(outlook).Move(id, null, changed, to, out _, out string? error, withDays);
        Assert.Null(error);
        return moved!;
    }

    private static (int A, int B) InTheCalendars(Outlook outlook) => (outlook.DaysIn("AC"), outlook.DaysIn("BC"));

    /// <summary>Outlook itself leaves them in the first calendar, and has those that were set later in both once the contact is back.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AContactThatGoesToAnotherMailbox_TakesItsDaysAlong_AndHasThemOnce(bool later)
    {
        Outlook outlook = TwoCalendars(later);
        string id = "C1";
        foreach ((string to, (int, int) days) in new[] { ("B1", (0, 2)), ("A1", (2, 0)), ("B1", (0, 2)), ("A1", (2, 0)) })
        {
            ComContact moved = Moved(outlook, id, to);
            id = moved.EntryId;
            Assert.Equal(days, InTheCalendars(outlook));
            Assert.Equal(("1980-04-12", "2005-04-12"), (moved.Values["Birthday"], moved.Values["Anniversary"]));
        }

        // A person moved it: Outlook left its days here. What the move back makes there goes along, what the person's left is not touched.
        outlook = TwoCalendars(later);
        Contact byHand = ((Contact)outlook.GetItemFromID("C1")).Move(outlook.GetFolderFromID("B1"));
        Assert.Equal((2, 0), InTheCalendars(outlook));
        _ = Moved(outlook, byHand.EntryID, "A1");
        Assert.Equal((later ? 4 : 2, 0), InTheCalendars(outlook));

        // None is made that the user took out of the calendar.
        outlook = TwoCalendars(later);
        outlook.Appointments[0].Delete();
        Contact there = (Contact)outlook.GetItemFromID(Moved(outlook, "C1", "B1").EntryId);
        Assert.Equal((0, 1), InTheCalendars(outlook));
        Assert.Equal(new[] { "Anniversary", "Save", "Anniversary", "Save" }, there.Written);
    }

    /// <summary>The contact is moved all the same, and what is read back, which the answer compares with what was there, has what it lost.</summary>
    [Fact]
    public void ADayThatOutlookDoesNotTakeAgain_ShowsInWhatIsReadBack()
    {
        foreach ((int saves, string? birthday, int inTheFirst) in new[] { (0, (string?)"1980-04-12", 2), (1, null, 0) })
        {
            Outlook outlook = TwoCalendars();
            ((Contact)outlook.GetItemFromID("C1")).SavesBeforeItFails = saves;
            Assert.Equal(birthday, Moved(outlook, "C1", "B1").Values.GetValueOrDefault("Birthday"));
            Assert.Equal((inTheFirst, 0), InTheCalendars(outlook));
        }
    }

    /// <summary>A delete leaves them, as Outlook does. The undo of a contact that was made takes them away, and the undo of that brings them back.</summary>
    [Fact]
    public void ADelete_LeavesTheDays_UnlessItUndoesTheContact_AndWhatComesBackHasThem()
    {
        Outlook outlook = TwoCalendars();
        string deleted = Moved(outlook, "C1", null).EntryId;
        Assert.Equal((2, 0), InTheCalendars(outlook));
        string back = Moved(outlook, deleted, "A1").EntryId;
        Assert.Equal((2, 0), InTheCalendars(outlook));

        deleted = Moved(outlook, back, null, withDays: true).EntryId;
        Assert.Equal((0, 0, 2), (outlook.DaysIn("AC"), outlook.DaysIn("BC"), outlook.DaysIn("AD")));
        _ = Moved(outlook, deleted, "A1");
        Assert.Equal((2, 0), InTheCalendars(outlook));

        // One that is made again from its file, whose days went with a move.
        string run = ContactCopyFilesTests.NewRun();
        outlook = TwoCalendars();
        Contact contact = (Contact)outlook.GetItemFromID("C1");
        object birthday = contact.PropertyAccessor.Values[Days[0].Link];
        ComContactCopy copy = Work(outlook).Copy("C1", null, run, "0001", out _)!;
        outlook.Lose((Contact)outlook.GetItemFromID(Moved(outlook, "C1", "B1").EntryId));
        outlook.FillsIn = made =>
        {
            made.Birthday = Born;
            made.PropertyAccessor.Values[Days[0].Link] = birthday;
        };
        Assert.Equal(0, outlook.DaysIn("AC"));
        Assert.Equal("1980-04-12", Work(outlook).Restore(copy.MessageFile, "A1", out _, out string? error)!.Values["Birthday"]);
        Assert.Null(error);
        Assert.Equal(1, outlook.DaysIn("AC"));
    }

    [Fact]
    public void ACopy_MakesTheContactAgain_AndNeverFromAnotherFile()
    {
        string run = ContactCopyFilesTests.NewRun();
        Outlook outlook = OneMailbox();
        Part photo = new() { FileName = "ContactPicture.jpg" };
        photo.PropertyAccessor.Values[IsPhoto] = true;
        Contact contact = outlook.Put(
            new Contact("C1") { FullName = "Jane Doe", Body = "Notes", Attachments = new ListOf<Part>(new Part { FileName = "Card.pdf" }, photo) }
                .WithNotes(new object[] { (byte)1, (byte)2 }),
            "F1");

        ComContactCopy copy = Work(outlook).Copy("C1", null, run, "0001", out string? error)!;
        Assert.Null(error);
        Assert.Equal(new byte[] { 1, 2 }, File.ReadAllBytes(copy.NotesFile!));
        Assert.Equal("ContactPicture.jpg", File.ReadAllText(copy.PhotoFile!));
        Assert.Empty(contact.Written);

        ComContact again = Work(outlook).Restore(copy.MessageFile, "F2", out string? made, out error)!;
        Assert.Equal("made of a file", made);
        Assert.Equal(
            (null, "made of a file", "F2", "Jane Doe", "Jane at work"),
            (error, again.EntryId, again.Folder!.EntryId, again.Values["FullName"], again.Values["Email1DisplayName"]));
        Assert.Equal(copy.MessageFile, outlook.OpenedFile);
        Assert.Throws<ArgumentException>(() => Work(outlook).Restore(@"C:\jane.msg", "F2", out _, out _));
        Assert.Null(Work(outlook).Restore(copy.MessageFile, "FM", out _, out error));
        Assert.Equal("TargetNotAContactsFolder", error);

        // Outlook is asked before the save where it would put it.
        Outlook astray = new(new Mailbox("M1", 3, new Folder("F1", "Contacts")), new Mailbox("M2", 3, new Folder("B1", "Contacts"))) { MakesInto = "F1" };
        Assert.Null(Work(astray).Restore(copy.MessageFile, "B1", out made, out error));
        Assert.Equal((null, "NotWritten:it would go to another folder"), (made, error));
        Assert.DoesNotContain("Save", ((Contact)astray.GetItemFromID("made of a file")).Written);

        // Not made whole is not made: a name that is taken, and notes Outlook does not give.
        Assert.Null(Work(outlook).Copy("C1", null, run, "0001", out error));
        Assert.Equal("CopyFailed:IOException", error);
        contact.WithNotes(null);
        Assert.Null(Work(outlook).Copy("C1", null, run, "0002", out error));
        Assert.Equal("CopyFailed:COMException 0x80004005", error);
        Assert.False(File.Exists(run + @"\0002.msg"));
    }
}
