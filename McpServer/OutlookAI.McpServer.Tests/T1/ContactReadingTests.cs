// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary><c>list_contacts</c> and <c>read_contacts</c>, over contacts in memory.</summary>
public sealed class ContactReadingTests : IDisposable
{
    private readonly FakeContacts _contacts = new();
    private readonly DirectGateway _gateway;
    private readonly MailService _service;

    public ContactReadingTests()
    {
        _gateway = new DirectGateway(_contacts.Session);
        _service = new MailService(_gateway);
    }

    public void Dispose() => _service.Dispose();

    [Fact]
    public void AList_HasEveryFolder_AlsoAnEmptyOne_WithWhatACreateNeeds()
    {
        ComContactFolder work = _contacts.AddFolder();
        _contacts.AddFolder(path: "Contacts/Suppliers");
        ComContactFolder shared = _contacts.AddFolder("Team", shared: true);
        _contacts.AddFolder("Work", "Remembered", hidden: true);
        FakeContacts.Contact ana = _contacts.Add(work, "FullName", "Ana Example", "Email1Address", "ana@example.com", "JobTitle", "Planner");
        _contacts.Add(shared, "DLName", "The team", "Members", "Ana <ana@example.com>");

        ContactListOutcome list = _service.ListContacts();

        Assert.Equal(2, list.Matched);
        Assert.Null(list.Offset);
        Assert.Null(list.NextOffset);
        Assert.Null(list.NotRead);
        Assert.Null(list.Advice);
        Assert.Equal(new[] { "Contacts", "Contacts/Suppliers", "Contacts" }, list.Folders.Select(f => f.Folder));
        Assert.Equal(new[] { 1, 0, 1 }, list.Folders.Select(f => f.Matched));
        Assert.Equal(new bool?[] { null, null, true }, list.Folders.Select(f => f.Shared));
        Assert.Equal(TestFolders.FolderId("Work", "Contacts/Suppliers"), list.Folders[1].FolderId);
        Assert.Equal(TestFolders.StoreId("Team"), list.Folders[2].StoreId);

        ContactRowView row = Assert.Single(list.Folders[0].Contacts);
        Assert.Equal(ana.Modified!.Value.ToString("yyyy-MM-ddTHH:mm:ssZ", System.Globalization.CultureInfo.InvariantCulture), row.Mark);
        Assert.Null(row.Group);
        Assert.Equal(new[] { "FullName", "Email1Address" }, row.Fields.Keys);
        Assert.True(Assert.Single(list.Folders[2].Contacts).Group);
        Assert.DoesNotContain(nameof(IOutlookSession.TryReadContact), _contacts.Calls);
    }

    [Fact]
    public void AValueOutlookCutOffInItsTable_IsNamed()
    {
        ComContactFolder work = _contacts.AddFolder();
        _contacts.Add(work, "FullName", "Ana Example", "CompanyName", new string('x', OutlookComSession.TableTextLimit), "Email1Address", new string('y', OutlookComSession.TableTextLimit - 1));
        _contacts.Add(work, "FullName", "Bo Example");
        IReadOnlyList<ContactRowView> rows = _service.ListContacts().Folders[0].Contacts;
        Assert.Equal(new[] { "CompanyName" }, rows[0].CutOff);
        Assert.Null(rows[1].CutOff);
    }

    /// <summary>Nothing to look for is not "every contact": that answer would say that each of them matched.</summary>
    [Theory]
    [InlineData("@", false)]
    [InlineData("+ -", false)]
    [InlineData(" ", true)]
    [InlineData("", true)]
    public void AFilterWithoutALetterOrADigit_IsRefused_AndABlankOneIsNone(string filter, bool listsAll)
    {
        _contacts.Add(_contacts.AddFolder(), "FullName", "Ana Example");
        if (listsAll)
        {
            Assert.Equal("Ana Example", Names(_service.ListContacts(filter)));
            return;
        }

        ArgumentException refused = Assert.Throws<ArgumentException>(() => _service.ListContacts(filter));
        Assert.Contains("filter holds no letter and no digit", refused.Message, StringComparison.Ordinal);
        Assert.Contains("Leave it out to list every contact", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFilterAndAFolderAndAMailbox_EachListLess()
    {
        ComContactFolder work = _contacts.AddFolder();
        ComContactFolder home = _contacts.AddFolder("Home");
        _contacts.Add(work, "FullName", "Bo Example", "MobileTelephoneNumber", "+44 20 7946 0018");
        _contacts.Add(work, "FullName", "Ana Example");
        _contacts.Add(home, "FullName", "Ana Elsewhere");

        Assert.Equal("Ana Elsewhere, Ana Example, Bo Example", Names(_service.ListContacts()));
        Assert.Equal("Bo Example", Names(_service.ListContacts("(020) 7946-0018")));
        Assert.Equal("Ana Elsewhere", Names(_service.ListContacts("ana", storeId: TestFolders.StoreId("Home"))));
        Assert.Equal("Ana Example", Names(_service.ListContacts("ana", folderId: TestFolders.FolderId("Work", "Contacts"))));

        // By name inside its folder, however Outlook orders its table.
        Assert.Equal(new object[] { "Ana Example", "Bo Example" }, _service.ListContacts().Folders[0].Contacts.Select(c => c.Fields["FullName"]));
    }

    [Fact]
    public void AFolderThatIsNoneOrNotForContacts_IsRefusedByItsId()
    {
        _contacts.AddFolder();
        ArgumentException none = Assert.Throws<ArgumentException>(() => _service.ListContacts(folderId: TestFolders.FolderId("Work", "Gone")));
        Assert.Contains("No folder in this Outlook profile", none.Message, StringComparison.Ordinal);

        _contacts.Fails = (member, _) => member == nameof(IOutlookSession.TryDescribeContactFolder) ? new("NotAContactsFolder") : null;
        ArgumentException other = Assert.Throws<ArgumentException>(() => _service.ListContacts(folderId: TestFolders.FolderId("Work", "Inbox")));
        Assert.Contains("is not a contacts folder", other.Message, StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => _service.ListContacts(folderId: "Contacts"));
        Assert.Throws<ArgumentException>(() => _service.ListContacts(offset: -1));
    }

    [Fact]
    public void WhatCouldNotBeRead_IsNamed_AndTheRestIsListed()
    {
        ComContactFolder work = _contacts.AddFolder();
        ComContactFolder home = _contacts.AddFolder("Home");
        _contacts.Add(work, "FullName", "Ana Example");
        _contacts.Add(home, "FullName", "Bo Example");
        _contacts.NotRead.Add(new ComNotRead("Archive", null, "it did not open"));
        _contacts.Fails = (member, nth) => member == nameof(IOutlookSession.ReadContactRows) && nth == 1
            ? new(Exception: new COMException("a text of Outlook's", unchecked((int)0x80040115)))
            : null;

        ContactListOutcome list = _service.ListContacts();

        Assert.Equal("Bo Example", Names(list));
        Assert.Equal(2, list.Folders.Count);
        Assert.Equal(new[] { "Archive", "Work" }, list.NotRead!.Select(n => n.Store));
        Assert.Equal("Contacts", list.NotRead![1].Folder);
        Assert.Contains("0x80040115", list.NotRead![1].Reason, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("missing", list.Advice, StringComparison.Ordinal);
    }

    /// <summary>The size is counted in bytes: a character outside plain English is more of a token than a plain letter is.</summary>
    [Theory]
    [InlineData("Ana Example ")]
    [InlineData("Zo\u00EB \"\u03A9\" O'Example & \u5C71\u7530\u82B1\u5B50 \U0001F600 ")]
    public void ALongList_ComesInPagesThatHoldEveryContactOnce_WithTheSameIds(string name)
    {
        ComContactFolder work = _contacts.AddFolder();
        ComContactFolder home = _contacts.AddFolder("Home");
        for (int i = 0; i < 700; i++)
        {
            _contacts.Add(i < 500 ? work : home, "FullName", name + i.ToString("D3", System.Globalization.CultureInfo.InvariantCulture),
                "Email1Address", "ana." + i + "@example.com", "MobileTelephoneNumber", "+44 20 7946 0018");
        }

        _contacts.RowsPerPage = 90;
        List<string> names = new();
        List<string> ids = new();
        int pages = 0;
        int? offset = 0;
        while (offset != null)
        {
            ContactListOutcome page = _service.ListContacts(offset: offset.Value);
            int bytes = JsonSerializer.SerializeToUtf8Bytes(page, OutlookTools.Json).Length;
            Assert.InRange(bytes, page.NextOffset == null ? 1 : MailService.ContactAnswerChars / 2, MailService.ContactAnswerChars * 11 / 10);
            Assert.Equal(700, page.Matched);
            Assert.Equal(new[] { 500, 200 }, page.Folders.Select(f => f.Matched));
            Assert.Equal(offset == 0 ? null : offset, page.Offset);
            names.AddRange(page.Folders.SelectMany(f => f.Contacts).Select(c => (string)c.Fields["FullName"]));
            ids.AddRange(page.Folders.SelectMany(f => f.Contacts).Select(c => c.Id));
            offset = page.NextOffset;
            pages++;
        }

        Assert.InRange(pages, 2, 10);
        Assert.Equal(Enumerable.Range(0, 700).Select(i => name + i.ToString("D3", System.Globalization.CultureInfo.InvariantCulture)), names);
        Assert.Equal(700, ids.Distinct().Count());
        Assert.Equal(ids[0], _service.ListContacts().Folders[0].Contacts[0].Id);
        Assert.Empty(_service.ListContacts(offset: 5000).Folders[0].Contacts);
    }

    /// <summary>Without an id a contact cannot be read or changed, and two without one are not one contact.</summary>
    [Fact]
    public void WhatHasNoIdInOutlooksTable_IsCountedAsNotRead_AndNotOffered()
    {
        ComContactFolder work = _contacts.AddFolder();
        _contacts.Add(work, "FullName", "Ana Example");
        _contacts.Add(work, "FullName", "Bo Example").EntryId = string.Empty;
        _contacts.Add(work, "FullName", "Cem Example").EntryId = string.Empty;

        ContactListOutcome list = _service.ListContacts();

        Assert.Equal("Ana Example", Names(list));
        Assert.Equal(1, list.Matched);
        NotReadView unread = Assert.Single(list.NotRead!);
        Assert.Equal(("Work", "Contacts"), (unread.Store, unread.Folder));
        Assert.StartsWith("Outlook gave no id for 2 of what is in it", unread.Reason, StringComparison.Ordinal);
    }

    [Fact]
    public void ThePagesAfterTheFirst_AskOutlookNothing_UntilSomethingCanHaveChanged()
    {
        ComContactFolder work = _contacts.AddFolder();
        _contacts.AddFolder(path: "Contacts/Empty");
        for (int i = 0; i < 700; i++)
        {
            _contacts.Add(work, "FullName", "Ana Example " + i.ToString("D3", System.Globalization.CultureInfo.InvariantCulture), "Email1Address", "ana." + i + "@example.com");
        }

        int Asked(Func<ContactListOutcome> list, out ContactListOutcome page)
        {
            int before = _contacts.Calls.Count;
            page = list();
            return _contacts.Calls.Count - before;
        }

        Assert.NotEqual(0, Asked(() => _service.ListContacts("example"), out ContactListOutcome first));
        Assert.Equal(0, Asked(() => _service.ListContacts("example", offset: first.NextOffset!.Value), out ContactListOutcome second));
        Assert.Equal(700, second.Matched);
        Assert.Equal("Ana Example " + first.NextOffset!.Value.ToString("D3", System.Globalization.CultureInfo.InvariantCulture), second.Folders[0].Contacts[0].Fields["FullName"]);

        // Another list, the first page again, a change, and an Outlook that ended: each is read anew.
        Assert.NotEqual(0, Asked(() => _service.ListContacts(offset: first.NextOffset.Value), out _));
        Assert.NotEqual(0, Asked(() => _service.ListContacts("example"), out _));
        _service.ChangeContacts(new[]
        {
            new ContactChangeRequest { Action = "create", FolderId = TestFolders.FolderId("Work", "Contacts"), Fields = new Dictionary<string, object?> { ["FullName"] = "Aaa Example" } },
        });
        Assert.NotEqual(0, Asked(() => _service.ListContacts("example", offset: first.NextOffset.Value), out ContactListOutcome changed));
        Assert.Equal(701, changed.Matched);
        _gateway.SayOutlookIsGone();
        Assert.NotEqual(0, Asked(() => _service.ListContacts("example", offset: first.NextOffset.Value), out _));
    }

    [Fact]
    public void TwoLongListsInTurns_EachGoOnInTheirOwn_AndAPageFromANewListSaysSo()
    {
        ComContactFolder work = _contacts.AddFolder();
        for (int i = 0; i < 700; i++)
        {
            _contacts.Add(work, "FullName", "Ana Example " + i.ToString("D3", System.Globalization.CultureInfo.InvariantCulture), "Email1Address", "ana." + i + "@example.com");
        }

        ContactListOutcome first = _service.ListContacts("example");
        int next = first.NextOffset!.Value;
        string expected = "Ana Example " + next.ToString("D3", System.Globalization.CultureInfo.InvariantCulture);
        string FirstName(ContactListOutcome page) => (string)page.Folders[0].Contacts[0].Fields["FullName"];
        _ = _service.ListContacts();

        // A person adds one that comes first. A page of a new list would begin with the last contact of the page before.
        _contacts.Add(work, "FullName", "Aaa Example");
        ContactListOutcome second = _service.ListContacts("example", offset: next);
        Assert.Equal(expected, FirstName(second));
        Assert.Null(second.Advice);

        // After four other questions the list is not kept any more, and so it is after a change through the tools.
        foreach (string filter in new[] { "ana", "ana example", "com", "ana. example" })
        {
            Assert.NotNull(_service.ListContacts(filter).NextOffset);
        }

        ContactListOutcome anew = _service.ListContacts("example", offset: next);
        Assert.NotEqual(expected, FirstName(anew));
        Assert.Contains("is not kept any more, so this page is from a new one", anew.Advice, StringComparison.Ordinal);
        Assert.Contains("start again at offset 0", anew.Advice, StringComparison.Ordinal);
        Assert.Null(_service.ListContacts("example", offset: next).Advice);
        _service.ChangeContacts(new[]
        {
            new ContactChangeRequest { Action = "create", FolderId = TestFolders.FolderId("Work", "Contacts"), Fields = new Dictionary<string, object?> { ["FullName"] = "Aab Example" } },
        });
        Assert.Contains("start again at offset 0", _service.ListContacts("example", offset: next).Advice, StringComparison.Ordinal);
    }

    [Fact]
    public void WithVeryManyFolders_APageNamesThoseOfItsContacts_AndCountsTheOthers()
    {
        for (int f = 0; f < 150; f++)
        {
            ComContactFolder folder = _contacts.AddFolder("Team", "Contacts/" + f.ToString("D3", System.Globalization.CultureInfo.InvariantCulture), shared: true);
            for (int i = 0; i < (f == 0 ? 0 : 10); i++)
            {
                _contacts.Add(folder, "FullName", "Ana Example " + i, "Email1Address", "ana." + i + "@example.com");
            }
        }

        List<string> ids = new();
        int pages = 0;
        int? offset = 0;
        while (offset != null)
        {
            ContactListOutcome page = _service.ListContacts(offset: offset.Value);
            Assert.InRange(JsonSerializer.SerializeToUtf8Bytes(page, OutlookTools.Json).Length, 1, MailService.ContactAnswerChars * 11 / 10);
            Assert.Equal(1490, page.Matched);
            Assert.All(page.Folders, f => Assert.NotEmpty(f.Contacts));
            Assert.Equal(150, page.Folders.Count + page.FoldersNotNamed);
            Assert.Contains("foldersNotNamed", page.Advice, StringComparison.Ordinal);
            ids.AddRange(page.Folders.SelectMany(f => f.Contacts).Select(c => c.Id));
            offset = page.NextOffset;
            pages++;
        }

        Assert.Equal(1490, ids.Distinct().Count());
        Assert.InRange(pages, 2, 15);
    }

    [Fact]
    public void AContact_IsReadWhole()
    {
        FakeContacts.Contact ana = _contacts.Add(_contacts.AddFolder("Team", shared: true),
            "FullName", "Ana Example", "Birthday", "1980-02-29", "Categories", "Friends\nWork", "Journal", "true", "Body", "one\r\ntwo");
        ana.OwnFields["Shoe size"] = "38";
        ana.HasPhoto = true;
        ana.Unread.Add("Spouse");
        string id = _service.ListContacts().Folders[0].Contacts[0].Id;

        ContactView contact = Assert.Single(_service.ReadContacts(new[] { id }).Contacts);

        Assert.Equal(id, contact.Id);
        Assert.Null(contact.Error);
        Assert.Equal(TestFolders.FolderId("Team", "Contacts"), contact.FolderId);
        Assert.Equal("Contacts", contact.Folder);
        Assert.True(contact.Shared);
        Assert.Equal(new[] { "FullName", "Birthday", "Categories", "Journal", "Body" }, contact.Fields!.Keys);
        Assert.Equal(new[] { "Friends", "Work" }, contact.Fields["Categories"]);
        Assert.Equal(true, contact.Fields["Journal"]);
        Assert.Equal("one\ntwo", contact.Fields["Body"]);
        Assert.Null(contact.NotesHaveFormatting);
        Assert.Equal("38", contact.OwnFields!["Shoe size"]);
        ContactAttachmentView picture = Assert.Single(contact.Attachments!);
        Assert.True(picture.Photo);
        Assert.Equal(1, picture.Index);
        Assert.Equal(new[] { "Spouse" }, contact.NotRead);

        // As it goes out: the words an assistant reads, and nothing that is not there.
        string json = JsonSerializer.Serialize(contact, OutlookTools.Json);
        Assert.Contains("\"Categories\":[\"Friends\",\"Work\"]", json, StringComparison.Ordinal);
        Assert.Contains("\"photo\":true", json, StringComparison.Ordinal);
        Assert.DoesNotContain("null", json, StringComparison.Ordinal);

        ana.FormattedNotes = "a hash";
        Assert.True(_service.ReadContacts(new[] { id }).Contacts[0].NotesHaveFormatting);
    }

    [Fact]
    public void AnIdThatDoesNotOpen_HasItsOwnErrorInItsPlace()
    {
        ComContactFolder work = _contacts.AddFolder();
        FakeContacts.Contact ana = _contacts.Add(work, "FullName", "Ana Example");
        FakeContacts.Contact bo = _contacts.Add(work, "FullName", "Bo Example");
        string[] ids = _service.ListContacts().Folders[0].Contacts.Select(c => c.Id).ToArray();
        _contacts.All.Remove(ana);

        ContactReadOutcome read = _service.ReadContacts(new[] { ids[0], "h999", "nonsense", ids[1], bo.EntryId });

        Assert.Null(read.Next);
        Assert.Equal(new[] { ids[0], "h999", "nonsense", ids[1], bo.EntryId }, read.Contacts.Select(c => c.Id));
        Assert.Contains("any more", read.Contacts[0].Error, StringComparison.Ordinal);
        Assert.Contains("list_contacts", read.Contacts[1].Error, StringComparison.Ordinal);
        Assert.NotNull(read.Contacts[2].Error);
        Assert.All(read.Contacts.Skip(3), c => Assert.Equal("Bo Example", c.Fields!["FullName"]));
        Assert.Throws<ArgumentException>(() => _service.ReadContacts(Array.Empty<string>()));

        _contacts.Fails = (member, _) => member == nameof(IOutlookSession.TryReadContact) ? new("NotAContact") : null;
        Assert.Contains("read shows it", _service.ReadContacts(new[] { ids[1] }).Contacts[0].Error, StringComparison.Ordinal);
    }

    [Fact]
    public void WhatDoesNotFit_IsNamedToAskNext_AndOneContactIsNeverCut()
    {
        ComContactFolder work = _contacts.AddFolder();
        string notes = new('x', MailService.ContactAnswerChars + 1);
        for (int i = 0; i < 3; i++)
        {
            _contacts.Add(work, "FullName", "Ana Example " + i, "Body", notes);
        }

        string[] ids = _service.ListContacts().Folders[0].Contacts.Select(c => c.Id).ToArray();
        List<string> read = new();
        IReadOnlyList<string>? next = ids;
        while (next != null)
        {
            ContactReadOutcome answer = _service.ReadContacts(next);
            Assert.Equal(notes, Assert.Single(answer.Contacts).Fields!["Body"]);
            read.Add(answer.Contacts[0].Id);
            next = answer.Next;
        }

        Assert.Equal(ids, read);
    }

    [Fact]
    public void WhenOutlookStopsAnswering_WhatWasReadIsGiven_AndTheRestIsNext()
    {
        ComContactFolder work = _contacts.AddFolder();
        _contacts.Add(work, "FullName", "Ana Example");
        _contacts.Add(work, "FullName", "Bo Example");
        string[] ids = _service.ListContacts().Folders[0].Contacts.Select(c => c.Id).ToArray();
        _contacts.Fails = (member, nth) => member == nameof(IOutlookSession.TryReadContact) && nth >= 2 ? new(Exception: new TimeoutException("no answer")) : null;

        ContactReadOutcome read = _service.ReadContacts(ids);

        Assert.Equal(ids[0], Assert.Single(read.Contacts).Id);
        Assert.Equal(new[] { ids[1] }, read.Next);
        Assert.Throws<TimeoutException>(() => _service.ReadContacts(read.Next));
    }

    private static string Names(ContactListOutcome list)
    {
        return string.Join(", ", list.Folders.SelectMany(f => f.Contacts).Select(c => (string)c.Fields["FullName"]).Order(StringComparer.Ordinal));
    }
}
