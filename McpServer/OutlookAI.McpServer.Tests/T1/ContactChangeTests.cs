// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <c>change_contacts</c> and <c>undo_contact_changes</c>, over contacts in memory that can fail at any step. The copies' journals are
/// real files, in the throwaway folder this test process has for its audit log.
/// </summary>
public sealed class ContactChangeTests : IDisposable
{
    private const string Copying = nameof(IOutlookSession.TryCopyContact);
    private const string Changing = nameof(IOutlookSession.TryChangeContact);
    private const string Moving = nameof(IOutlookSession.TryMoveContact);
    private const string Creating = nameof(IOutlookSession.TryCreateContact);

    private readonly FakeContacts _contacts = new();
    private readonly ComContactFolder _folder;
    private readonly ComContactFolder _suppliers;
    private DateTime _now = new(2030, 3, 1, 12, 0, 0, DateTimeKind.Utc);
    private MailService _service;

    public ContactChangeTests()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - these tests would write in the real folder");
        _folder = _contacts.AddFolder();
        _suppliers = _contacts.AddFolder(path: "Contacts/Suppliers");
        _service = NewService();
    }

    public void Dispose() => _service.Dispose();

    // ------------------------------------------------------------------ what a call does

    [Fact]
    public void EachAction_IsDoneInOrder_AndGivesTheIdAndMarkToGoOnWith()
    {
        ComContactFolder home = _contacts.AddFolder("Home");
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        FakeContacts.Contact cem = Add("Cem Example");
        string[] listed = _service.ListContacts().Folders[0].Contacts.Select(c => c.Id).ToArray();
        int auditLines = AuditLines.Count(AuditLog.EffectiveLogPath);

        ContactChangesOutcome done = Change(
            new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts/Suppliers"), Fields = Fields(("FullName", "Dee Example")) },
            Entry("Change", ana, ("fullname", "Ana Other"), ("Categories", new[] { "Friends", "Work" })),
            new ContactChangeRequest { Action = "move", Id = listed[1], Mark = MarkOf(bo), FolderId = TestFolders.FolderId("Home", "Contacts") },
            Entry("delete", cem));

        Assert.Equal(4, done.Done);
        Assert.Equal(new[] { "create", "change", "move", "delete" }, done.Entries.Select(e => e.Action));
        Assert.All(done.Entries, e => Assert.True(e.Done && e.Error == null && e.Outcome == null, e.Error));
        Assert.Equal("Ana Other", _contacts.NamesIn());
        Assert.Equal("Dee Example", _contacts.NamesIn(path: "Contacts/Suppliers"));
        Assert.Equal("Bo Example", _contacts.NamesIn("Home"));
        Assert.Equal("Cem Example", _contacts.NamesIn(path: null));
        Assert.Equal("Friends\nWork", ana.Values["Categories"]);
        Assert.Equal(_contacts.All.Single(c => c.Folder == home), bo);

        // The ids a list gave go on working after a move, and the new mark is the one to give next.
        Assert.Equal(listed[1], done.Entries[2].Id);
        Assert.Equal(TestFolders.FolderId("Home", "Contacts"), done.Entries[2].FolderId);
        Assert.Null(done.Entries[3].Mark);
        ContactView moved = Assert.Single(_service.ReadContacts(new[] { listed[1] }).Contacts);
        Assert.Equal(done.Entries[2].Mark, moved.Mark);
        Assert.Equal("Bo Example", moved.Fields!["FullName"]);

        // A copy before every write to a contact that was there.
        Assert.Equal(
            new[] { Creating, Copying, Changing, Copying, Moving, Copying, Moving },
            _contacts.Calls.SkipWhile(c => c != Creating).Where(c => c is Creating or Copying or Changing or Moving).Take(7));

        // Ninety days from the day of the change.
        Assert.Equal("2030-05-30", done.UndoUntil);
        IReadOnlyList<string> audited = AuditLines.After(AuditLog.EffectiveLogPath, auditLines).Where(line => line.Contains(done.Run!, StringComparison.Ordinal)).ToList();
        Assert.Equal(4, audited.Count);
        Assert.All(audited, line => Assert.DoesNotContain("Example", line, StringComparison.OrdinalIgnoreCase));
        Assert.Contains("FullName,Categories", audited[1], StringComparison.Ordinal);
    }

    [Fact]
    public void TwoEntriesForOneContact_TheSecondGoesOnWithWhatTheFirstLeft()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ContactChangesOutcome done = Change(
            Entry("change", ana, ("FullName", "Ana Other")),
            Move(ana, "Contacts/Suppliers"),
            Entry("change", ana, ("JobTitle", "Planner")));

        Assert.Equal(3, done.Done);
        Assert.Equal("Ana Other", _contacts.NamesIn(path: "Contacts/Suppliers"));
        Assert.Equal("Planner", ana.Values["JobTitle"]);
        Assert.Single(done.Entries.Select(e => e.Id).Distinct());

        Undo(done.Run!, 3);
        Assert.Equal("Ana Example", _contacts.NamesIn());
        Assert.False(ana.Values.ContainsKey("JobTitle"));
    }

    [Fact]
    public void WhatOutlookMadeOfAValue_IsTold()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ana.Values["FirstName"] = "Ana";
        _contacts.OnSave = values =>
        {
            values["MobileTelephoneNumber"] = "+44 20 7946 0018";
            values["FirstName"] = "Anna";
            values["Email1DisplayName"] = "Anna (anna@example.com)";
            values["Body"] = "a note\r\n";
        };

        ContactChangeView entry = Change(Entry("change", ana, ("FullName", "Anna Example"), ("MobileTelephoneNumber", "02079460018"), ("Body", "a note"))).Entries[0];

        Assert.True(entry.Done);
        Assert.Equal(new[] { "FirstName", "MobileTelephoneNumber" }, entry.StoredOtherwise!.Keys.Order(StringComparer.Ordinal));
        Assert.Equal("02079460018", entry.StoredOtherwise["MobileTelephoneNumber"].Asked);
        Assert.Equal("+44 20 7946 0018", entry.StoredOtherwise["MobileTelephoneNumber"].Stored);
        Assert.Null(entry.StoredOtherwise["FirstName"].Asked);
        Assert.Equal("Ana", entry.StoredOtherwise["FirstName"].Was);
        Assert.Equal("Anna", entry.StoredOtherwise["FirstName"].Stored);
        Assert.Equal("Email1DisplayName", Assert.Single(entry.FilledIn!).Key);
    }

    [Fact]
    public void WhatAMoveLoses_IsTold()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ana.OwnFields["Shoe size"] = "38";
        ComContactFolder home = _contacts.AddFolder("Home");
        _contacts.Fails = (member, _) =>
        {
            if (member == Moving)
            {
                ana.OwnFields.Clear();
            }

            return null;
        };

        ContactChangeView entry = Change(new ContactChangeRequest
        {
            Action = "move", Id = ana.EntryId, Mark = MarkOf(ana), FolderId = TestFolders.FolderId("Home", "Contacts"),
        }).Entries[0];

        Assert.True(entry.Done);
        Assert.Equal(home, ana.Folder);
        ContactStoredView lost = entry.StoredOtherwise!["ownFields.Shoe size"];
        Assert.Equal("38", lost.Was);
        Assert.Equal(string.Empty, lost.Stored);
    }

    // ------------------------------------------------------------------ the check before anything is written

    [Fact]
    public void EveryFaultIsNamedByItsEntry_AndNothingIsWritten()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact team = _contacts.Add(_folder, "DLName", "The team");
        string before = Everything();

        string refused = Refused(
            Entry("change", ana, ("FullName", "Ana Other")),
            new ContactChangeRequest { Action = "merge" },
            Entry("change", ana, ("MobilePhone", "020 7946 0018"), ("Birthday", "soon"), ("ReminderTime", "2026-01-01"), ("Photo", @"C:\not\there.jpg"), ("Spouse", null)),
            new ContactChangeRequest { Action = "change", Id = ana.EntryId, Mark = "2020-01-01T00:00:00Z", Fields = Fields(("FullName", "Ana")) },
            new ContactChangeRequest { Action = "delete", Id = ana.EntryId },
            new ContactChangeRequest { Action = "move", Id = "h999", Mark = "m", FolderId = "Contacts" },
            Entry("delete", ana, ("FullName", "Ana")),
            new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", "")) },
            Entry("change", team, ("FullName", "Team"), ("Photo", "")),
            Entry("change", ana, ("Members", new[] { "bo@example.com" }), ("NotesFile", @"C:\x.rtf")),
            Entry("change", ana));

        Assert.StartsWith("Nothing was written.", refused, StringComparison.Ordinal);
        Assert.DoesNotContain("Entry 1:", refused, StringComparison.Ordinal);
        foreach (string fault in new[]
        {
            "Entry 2: action is one of: create, change, move, delete.",
            "Entry 3: There is no field 'MobilePhone'.",
            "Entry 3: Birthday is a date: give yyyy-MM-dd.",
            "Entry 3: ReminderTime can only be read.",
            "Entry 3: Photo 'C:\\not\\there.jpg'",
            "Entry 3: Spouse is null",
            "Entry 4: The contact was changed after this mark.",
            "Entry 5: delete needs mark.",
            "Entry 6: There is no contact with the id 'h999'",
            "Entry 6: 'folder_id'",
            "Entry 7: delete takes no fields.",
            "Entry 8: The new contact would be empty.",
            "Entry 9: FullName is not a field of a contact group.",
            "Entry 9: Photo is not a field of a contact group.",
            "Entry 10: Members is not a field of a contact.",
            "Entry 10: There is no field 'NotesFile'.",
            "Entry 11: change needs fields.",
            "MobileTelephoneNumber, ",
        })
        {
            Assert.Contains(fault, refused, StringComparison.Ordinal);
        }

        Assert.Equal(before, Everything());
        Assert.DoesNotContain(_contacts.Calls, c => c is Copying or Changing or Moving or Creating);
        Assert.Throws<ArgumentException>(() => _service.ChangeContacts(Array.Empty<ContactChangeRequest>()));
    }

    /// <summary>Outlook goes to this address by itself when the contact is invited to a meeting, so nobody but the user puts one there.</summary>
    [Fact]
    public void TheAddressOutlookFetchesFreeTimesFrom_CanBeReadAndNotWritten()
    {
        FakeContacts.Contact ana = Add("Ana Example", "InternetFreeBusyAddress", "http://example.com/ana.vfb");
        Assert.Contains("Entry 1: InternetFreeBusyAddress can only be read.", Refused(Entry("change", ana, ("InternetFreeBusyAddress", @"file://\\example.com\a.vfb"))), StringComparison.Ordinal);
        Assert.Equal("http://example.com/ana.vfb", _service.ReadContacts(new[] { ana.EntryId }).Contacts[0].Fields!["InternetFreeBusyAddress"]);
    }

    [Fact]
    public void AContactInASharedMailbox_IsWrittenOnlyWhenTheCallNamesIt()
    {
        ComContactFolder shared = _contacts.AddFolder("Team", shared: true);
        FakeContacts.Contact ana = _contacts.Add(shared, "FullName", "Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        ContactChangeRequest[] changes =
        {
            Entry("change", ana, ("FullName", "Ana Other")),
            new() { Action = "move", Id = bo.EntryId, Mark = MarkOf(bo), FolderId = TestFolders.FolderId("Team", "Contacts") },
        };

        string refused = Refused(changes);
        Assert.Contains("Entry 1: The contact is in 'Team'", refused, StringComparison.Ordinal);
        Assert.Contains("Entry 2: The folder is in 'Team'", refused, StringComparison.Ordinal);
        Assert.Contains("[\"" + TestFolders.StoreId("Team") + "\"]", refused, StringComparison.Ordinal);
        Assert.Contains(
            "shared_store_ids: ",
            Assert.Throws<OperationOutcomeException>(() => _service.ChangeContacts(changes, new[] { "Team" })).Message,
            StringComparison.Ordinal);

        Assert.Equal(2, _service.ChangeContacts(changes, new[] { TestFolders.StoreId("Team") }).Done);
        Assert.Equal("Ana Other, Bo Example", _contacts.NamesIn("Team"));
    }

    [Fact]
    public void AContactInAFolderOfMail_IsNotWritten_AndOneTakenOutOfDeletedItems_GoesBackThere()
    {
        FakeContacts.Contact ana = _contacts.Add(_contacts.AddFolder(path: "Inbox", forContacts: false), "FullName", "Ana Example");
        foreach (ContactChangeRequest change in new[] { Entry("change", ana, ("JobTitle", "Planner")), Move(ana, "Contacts"), Entry("delete", ana) })
        {
            Assert.Contains("Entry 1: The contact is in 'Inbox', which is no contacts folder", Refused(change), StringComparison.Ordinal);
        }

        FakeContacts.Contact bo = Add("Bo Example");
        Change(Entry("delete", bo));
        ContactChangesOutcome back = Change(Move(bo, "Contacts/Suppliers"));
        Assert.Equal(1, back.Done);
        ContactUndoOutcome undone = Undo(back.Run!, 1);
        Assert.Equal("Bo Example", _contacts.NamesIn(path: null));
        Undo(undone.Run!, 1);
        Assert.Equal("Bo Example", _contacts.NamesIn(path: "Contacts/Suppliers"));

        // One that is gone for good is not made again in Deleted Items.
        FakeContacts.Contact cem = Add("Cem Example");
        Change(Entry("delete", cem));
        string run = Change(Move(cem, "Contacts/Suppliers")).Run!;
        _contacts.All.Remove(cem);
        NotUndone(run, "It was moved or deleted after this run, so it was left as it is.");
    }

    [Fact]
    public void AFolderOutlookKeepsForItself_IsNotWritten()
    {
        ComContactFolder hidden = _contacts.AddFolder(path: "Remembered", hidden: true);
        FakeContacts.Contact ana = _contacts.Add(hidden, "FullName", "Ana Example");
        Assert.Contains("keeps for itself", Refused(Entry("delete", ana)), StringComparison.Ordinal);
        Assert.Contains("keeps for itself", Refused(Move(Add("Bo Example"), "Remembered")), StringComparison.Ordinal);
    }

    /// <summary>Two times that do not read are not the same time.</summary>
    [Fact]
    public void AContactThatDoesNotSayWhenItWasLastChanged_IsNotWritten()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ContactChangesOutcome done = Change(Entry("change", ana, ("JobTitle", "Planner")));
        ContactChangeRequest next = Entry("change", ana, ("JobTitle", "Director"));
        DateTime? changed = ana.Modified;
        ana.Modified = null;

        Assert.Contains("Entry 1: Outlook does not say when this contact was last changed", Refused(next), StringComparison.Ordinal);
        NotUndone(done.Run!, "Outlook does not say when it was last changed");
        Assert.Equal("Planner", ana.Values["JobTitle"]);

        ana.Modified = changed;
        Undo(done.Run!, 1);
        Assert.False(ana.Values.ContainsKey("JobTitle"));
    }

    // ------------------------------------------------------------------ what goes wrong

    [Theory]
    [MemberData(nameof(NotReadyFailures.Names), MemberType = typeof(NotReadyFailures))]
    public void AWriteOutlookWasNotReadyFor_ChangedNothing_AndLeavesNothingToUndo(string why)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        _contacts.Fails = (called, _) => called == Changing ? new(Exception: NotReadyFailures.Create(why)) : null;

        ContactChangesOutcome done = Change(Entry("change", ana, ("FullName", "Ana Other")));

        ContactChangeView entry = Assert.Single(done.Entries);
        Assert.Equal("unchanged", entry.Outcome);
        Assert.Equal(NotReadyFailures.Create(why).Message, entry.Error);
        Assert.False(entry.Done);
        Assert.Null(done.Run);
        Assert.Null(done.UndoUntil);
    }

    /// <summary>A merge: the first contact takes over the values of the second, which is deleted after it.</summary>
    [Theory]
    [InlineData(Copying, "CopyFailed:notes", null, false, "unchanged")]
    [InlineData(Copying, null, "COM", false, "unchanged")]
    [InlineData(Copying, null, "timeout", false, "unchanged")]
    [InlineData(Changing, "FieldRefused:FullName (0x80020009)", null, false, "unchanged")]
    [InlineData(Changing, "FieldRefusedInWindow:FullName (0x80020009)", null, false, "unchanged")]
    [InlineData(Changing, "OpenWithUnsavedEdits", null, false, "unchanged")]
    [InlineData(Changing, "ChangedSince", null, false, "unchanged")]
    [InlineData(Changing, "NotWritten:0x80004005", null, false, "unchanged")]
    [InlineData(Changing, "COMException 0x80004005", null, true, "unknown")]
    [InlineData(Changing, "WrittenUnreadable:ItemNotFound", null, true, "applied")]
    [InlineData(Changing, null, "timeout", true, "unknown")]
    [InlineData(Changing, null, "busy", false, "unchanged")]
    [InlineData(Changing, null, "COM", false, "unknown")]
    public void TheDeleteOfAMerge_NeverRunsAfterAChangeThatFailed(string member, string? error, string? exception, bool after, string outcome)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact twin = Add("Ana Twin");
        _contacts.Fails = (called, nth) => called == member && nth == 1 ? new(error, Exception(exception), after) : null;

        ContactChangesOutcome done = Change(Entry("change", ana, ("FullName", "Ana Merged")), Entry("delete", twin));

        Assert.Equal(outcome, done.Entries[0].Outcome);
        Assert.NotNull(done.Entries[0].Error);
        Assert.Equal(outcome == "applied", done.Entries[0].Done);
        Assert.Single(done.Entries);
        Assert.Equal("Entry 2 was not attempted, because the run stopped at entry 1.", done.NotAttempted);
        Assert.Contains("Ana Twin", _contacts.NamesIn(), StringComparison.Ordinal);
        Assert.DoesNotContain(Moving, _contacts.Calls);

        // A run to undo is given when something was written, or may have been.
        Assert.Equal(outcome == "unchanged", done.Run == null);
        if (member == Copying)
        {
            Assert.DoesNotContain(Changing, _contacts.Calls);
            Assert.Contains("copied first", done.Entries[0].Error, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void AContactThatChangesWhileTheCallRuns_IsNotWrittenOver()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        _contacts.Fails = (member, _) =>
        {
            if (member == Changing)
            {
                _contacts.Touch(ana, "JobTitle", "Planner");
            }

            return null;
        };

        ContactChangeView entry = Change(Entry("change", ana, ("JobTitle", ""))).Entries[0];
        Assert.False(entry.Done);
        Assert.Contains("changed after it was read", entry.Error, StringComparison.Ordinal);
        Assert.Equal("Planner", ana.Values["JobTitle"]);
    }

    [Fact]
    public void APictureThatIsNotInTheCopy_IsNotReplaced()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ana.HasPhoto = true;
        ContactChangeRequest change = Entry("change", ana, ("Photo", ""));
        Assert.Equal(1, Change(change).Done);
        Assert.False(ana.HasPhoto);

        ana.HasPhoto = true;
        IOutlookSession session = _contacts.Session;
        using MailService service = new(new DirectGateway(ForwardingSession.Create((member, args) =>
        {
            object? answer = member.Invoke(session, args);
            return answer is ComContactCopy copy ? new ComContactCopy(copy.MessageFile, copy.NotesFile, null) : answer;
        })));
        ContactChangeView entry = service.ChangeContacts(new[] { Entry("change", ana, ("Photo", "")) }).Entries[0];
        Assert.False(entry.Done);
        Assert.Contains("picture", entry.Error, StringComparison.Ordinal);
        Assert.True(ana.HasPhoto);
    }

    [Fact]
    public void ACallThatIsCancelledBeforeItWrote_EndsAsACancelledCall_AndAfterThatTellsWhatItDid()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        ContactChangeRequest[] changes = { Entry("delete", ana), Entry("delete", bo) };
        _contacts.Fails = (member, nth) => member == Copying && nth == 1 ? new(Exception: new OperationCanceledException()) : null;
        Assert.Throws<OperationCanceledException>(() => Change(changes));
        Assert.Equal("Ana Example, Bo Example", _contacts.NamesIn());

        _contacts.Fails = (member, nth) => member == Copying && nth == 3 ? new(Exception: new OperationCanceledException()) : null;
        ContactChangesOutcome done = Change(changes);
        Assert.Equal(1, done.Done);
        Assert.Equal("unchanged", done.Entries[1].Outcome);
        Assert.Equal("Bo Example", _contacts.NamesIn());
        Assert.NotNull(done.Run);
    }

    /// <summary>The journal is held by another program: before the write nothing is written, and after it that is told and the run stops.</summary>
    [Theory]
    [InlineData(Copying, false)]
    [InlineData(Moving, true)]
    public void AJournalThatCannotBeWritten_StopsTheRun(string heldDuring, bool written)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        HashSet<string> before = Directory.Exists(ContactCopyFolder.Root) ? Directory.GetDirectories(ContactCopyFolder.Root).ToHashSet() : new();
        FileStream? held = null;
        _contacts.Fails = (member, _) =>
        {
            if (member == heldDuring && held == null)
            {
                string run = Directory.GetDirectories(ContactCopyFolder.Root).Single(d => !before.Contains(d));
                held = new FileStream(Path.Combine(run, "journal.jsonl"), FileMode.Open, FileAccess.Read, FileShare.None);
            }

            return null;
        };

        try
        {
            ContactChangesOutcome done = Change(Entry("delete", ana), Entry("delete", bo));
            Assert.Equal(written, done.Entries[0].Done);
            Assert.Equal(written ? "applied" : "unchanged", done.Entries[0].Outcome);
            Assert.Contains(written ? "could not be noted" : "copied first", done.Entries[0].Error, StringComparison.Ordinal);
            Assert.StartsWith("Entry 2 was not attempted", done.NotAttempted, StringComparison.Ordinal);
            Assert.Equal(written ? "Bo Example" : "Ana Example, Bo Example", _contacts.NamesIn());
        }
        finally
        {
            held?.Dispose();
        }
    }

    // ------------------------------------------------------------------ the size of an answer

    [Fact]
    public void ALongAnswer_LeavesOutWhatWasDone_AndSaysSo()
    {
        ContactChangeRequest[] changes = Enumerable.Range(1, 700)
            .Select(i => new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", "Ana Example " + i)) }).ToArray();
        ContactChangesOutcome done = Change(changes);
        Assert.Equal(700, done.Done);
        Assert.InRange(JsonSerializer.Serialize(done, OutlookTools.Json).Length, MailService.ContactAnswerChars / 2, MailService.ContactAnswerChars);
        int shown = done.Entries.Count;
        Assert.StartsWith($"{700 - shown} entries, from entry {shown + 1} on, do not fit in this answer. All of them were done.", done.LeftOut, StringComparison.Ordinal);
        Assert.Null(done.NotAttempted);

        // An undo that is refused for every contact but one.
        _contacts.All.Skip(1).ToList().ForEach(c => _contacts.Touch(c, "JobTitle", "Planner"));
        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);
        Assert.Equal(1, undone.Done);
        Assert.InRange(JsonSerializer.Serialize(undone, OutlookTools.Json).Length, MailService.ContactAnswerChars / 2, MailService.ContactAnswerChars * 11 / 10);
        Assert.Contains(" Not done: ", undone.LeftOut, StringComparison.Ordinal);
        Assert.Contains(", 3, 2. The others were done.", undone.LeftOut, StringComparison.Ordinal);
    }

    /// <summary>"Not done" invites to do it again, and then it is there twice.</summary>
    [Theory]
    [InlineData(null, null, "It was done.")]
    [InlineData(null, "timeout", "Not known whether it was done, so look before you do it again: 2.")]
    [InlineData("WrittenUnreadable:0x80004005", null, "Done, but look at it: 2.")]
    [InlineData("NotWritten:0x80004005", null, "Not done: 2.")]
    public void AnEntryThatDoesNotFit_IsNamedByWhatBecameOfIt(string? error, string? exception, string said)
    {
        // The first answer says what Outlook made of long notes, and takes all the room there is.
        string notes = new string('n', MailService.ContactAnswerChars / 2);
        _contacts.OnSave = values => values["Body"] = "N" + notes.Substring(1);
        _contacts.Fails = (member, nth) => member == Creating && nth == 2 && (error ?? exception) != null ? new(error, Exception(exception), AfterTheWork: true) : null;
        ContactChangeRequest first = Create("Ana Example");
        first.Fields = Fields(("FullName", "Ana Example"), ("Body", notes));
        ContactChangesOutcome done = Change(first, Create("Bo Example"));
        Assert.Equal(1, Assert.Single(done.Entries).Entry);
        Assert.Equal("Entry 2 does not fit in this answer. " + said + " list_contacts gives every contact as it is now.", done.LeftOut);
    }

    [Fact]
    public void WhatComesAfterTheEntryThatStoppedARun_IsOneLine()
    {
        _contacts.Fails = (member, nth) => member == Creating && nth == 10 ? new("NotWritten:0x80004005") : null;
        ContactChangesOutcome done = Change(Enumerable.Range(1, 500)
            .Select(i => new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", "Ana Example " + i)) }).ToArray());
        Assert.Equal((9, 10), (done.Done, done.Entries.Count));
        Assert.Equal("Entries 11 to 500 were not attempted, because the run stopped at entry 10.", done.NotAttempted);
        Assert.Null(done.LeftOut);
    }

    // ------------------------------------------------------------------ undo

    [Fact]
    public void EveryActionIsUndone_AndTheUndoIsUndoneAgain()
    {
        FakeContacts.Contact ana = Add("Ana Example", "Body", "old notes", "Categories", "Friends", "MobileTelephoneNumber", "020 7946 0018");
        ana.HasPhoto = true;
        FakeContacts.Contact bo = Add("Bo Example");
        FakeContacts.Contact cem = Add("Cem Example");
        string before = Everything();

        ContactChangesOutcome done = Change(
            new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", "Dee Example")) },
            Entry("change", ana, ("FullName", "Ana Other"), ("Body", "new notes"), ("Categories", ""), ("JobTitle", "Planner"), ("Photo", "")),
            Move(bo, "Contacts/Suppliers"),
            Entry("delete", cem));
        string after = Everything();
        Assert.Equal(4, done.Done);
        Assert.NotEqual(before, after);
        Assert.Empty(_contacts.DeletedWithDays);

        // The birthday of a contact the run made was in no calendar before it.
        ContactUndoOutcome undone = Undo(done.Run!, 4);
        Assert.Equal(new[] { "Dee Example" }, _contacts.DeletedWithDays);
        Assert.Equal(new[] { 4, 3, 2, 1 }, undone.Entries.Select(e => e.Entry));
        Assert.Equal(new[] { "delete", "move", "change", "create" }, undone.Entries.Select(e => e.Action));
        Assert.Equal(new[] { "Cem Example", "Bo Example", "Ana Example", "Dee Example" }, undone.Entries.Select(e => e.Contact));
        Assert.Equal("Dee Example", _contacts.NamesIn(path: null));
        Assert.Equal(before + "\nDeleted Items: FullName=Dee Example", Everything());
        Assert.Equal("old notes", ana.Values["Body"]);
        ContactRunView counted = Assert.Single(_service.ListContactRuns().Runs, r => r.Run == undone.Run);
        Assert.Equal((0, 1, 2, 1), (counted.Created, counted.Changed, counted.Moved, counted.Deleted));

        // Once, and by its own run again.
        OperationOutcomeException twice = Assert.Throws<OperationOutcomeException>(() => _service.UndoContactChanges(done.Run!));
        Assert.Equal("unchanged", twice.Outcome);
        Assert.Contains(undone.Run!, twice.Message, StringComparison.Ordinal);
        ContactUndoOutcome again = Undo(undone.Run!, 4);
        Assert.Equal(after, Everything());

        // The run stands again, so it is undone by its own name once more - and so on.
        Assert.Null(Assert.Single(_service.ListContactRuns().Runs, r => r.Run == done.Run).Undone);
        ContactUndoOutcome third = Undo(done.Run!, 4);
        Assert.Equal(new[] { "delete", "move", "change", "create" }, third.Entries.Select(e => e.Action));
        Assert.Equal(before + "\nDeleted Items: FullName=Dee Example", Everything());
        Assert.Equal("all", Assert.Single(_service.ListContactRuns().Runs, r => r.Run == done.Run).Undone);
        Assert.Equal("all", Assert.Single(_service.ListContactRuns().Runs, r => r.Run == undone.Run).Undone);
        Assert.Null(Assert.Single(_service.ListContactRuns().Runs, r => r.Run == again.Run).Undone);
        Assert.Throws<OperationOutcomeException>(() => _service.UndoContactChanges(done.Run!));
        Undo(third.Run!, 4);
        Assert.Equal(after, Everything());
    }

    /// <summary>Outlook fills the parts of an address and of a name from the whole, and makes the name shown with a new address itself.</summary>
    [Fact]
    public void AnUndo_PutsBackAllThatOutlookWorksOutFromOneAnother_TheEmptyFieldsToo()
    {
        FakeContacts.Contact ana = Add("Ana Example (planner)", "LastName", "Example", "BusinessAddress", "Main Street 1", "BusinessAddressStreet", "Main Street 1",
            "Email1Address", "ana@example.com", "Email1DisplayName", "Ana at work");
        string before = Everything();
        _contacts.OnSet = (name, values) =>
        {
            if (name == "BusinessAddress" && values.TryGetValue(name, out string? address))
            {
                values["BusinessAddressCity"] = address;
                values.Remove("BusinessAddressStreet");
            }
            else if (name.StartsWith("BusinessAddress", StringComparison.Ordinal))
            {
                values["BusinessAddress"] = string.Join("\n", new[] { "Street", "City" }.Select(p => values.GetValueOrDefault("BusinessAddress" + p)).OfType<string>());
            }
            else if (name == "FullName")
            {
                values["LastName"] = values[name].Split(' ')[^1];
            }
        };

        ContactChangesOutcome done = Change(
            Entry("change", ana, ("BusinessAddressStreet", "Main Street 2")),
            Entry("change", ana, ("FullName", "Ana Other")),
            Entry("change", ana, ("Email1Address", "ana.other@example.com")));
        Undo(done.Run!, 3);

        Assert.Equal(before, Everything());
        Assert.Equal(new[] { "Email1Address", "Email1DisplayName" }, _contacts.Given[3].Keys);
        Assert.Equal(new[] { "FullName", "Title", "FirstName", "MiddleName", "LastName", "Suffix", "Initials", "FileAs" }, _contacts.Given[4].Keys);
        Assert.Equal(7, _contacts.Given[5].Count);
        Assert.All(_contacts.Given[5].Keys, name => Assert.StartsWith("BusinessAddress", name, StringComparison.Ordinal));
    }

    /// <summary>Outlook gives every picture the same name, and notes that got a word in bold are the same text.</summary>
    [Fact]
    public void ANewPictureAndNewFormatting_AreNotWrittenOver_WhereTheRunSetThem()
    {
        FakeContacts.Contact ana = Add("Ana Example", "Body", "old notes");
        FakeContacts.Contact bo = Add("Bo Example");
        bo.HasPhoto = true;
        FakeContacts.Contact cem = Add("Cem Example", "Body", "notes");
        ContactChangesOutcome done = Change(
            Entry("change", ana, ("Body", "new notes")), Entry("change", bo, ("Photo", "")), Entry("change", cem, ("JobTitle", "Planner")));
        ana.FormattedNotes = "a word in bold";
        bo.PhotoBytes = 300;
        cem.FormattedNotes = "a word in bold";

        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);
        Assert.Equal(new[] { true, false, false }, undone.Entries.Select(e => e.Done));
        Assert.All(undone.Entries.Skip(1), e => Assert.Contains("changed after this run", e.Error, StringComparison.Ordinal));
        Assert.Equal(("new notes", 300), (ana.Values["Body"], bo.PhotoBytes));

        // The same for a picture that took the place of the run's, and both go back when nobody was there.
        ContactChangesOutcome photo = Change(Entry("change", bo, ("Photo", Picture())));
        int run = bo.PhotoBytes!.Value;
        bo.PhotoBytes = run + 1;
        Assert.Equal(0, _service.UndoContactChanges(photo.Run!).Done);
        bo.PhotoBytes = run;
        ana.FormattedNotes = null;
        Undo(photo.Run!, 1);
        Assert.Equal(300, bo.PhotoBytes);
        Assert.Equal(1, _service.UndoContactChanges(done.Run!).Done);
        Assert.Equal("old notes", ana.Values["Body"]);
    }

    [Fact]
    public void AMemberWithoutAnAddress_DoesNotKeepTheOthersFromComingBack_AndIsNamed()
    {
        FakeContacts.Contact team = _contacts.Add(_folder, "DLName", "The team", "Members", "Ana <ana@example.com>\nThe board\nBo <bo@example.com>");
        ContactChangesOutcome done = Change(Entry("change", team, ("DLName", "Another team"), ("Members", new[] { "Cem <cem@example.com>" })));

        ContactChangeView undone = Assert.Single(_service.UndoContactChanges(done.Run!).Entries);

        Assert.True(undone.Done);
        Assert.Equal(("The team", "Ana <ana@example.com>\nBo <bo@example.com>"), (team.Values["DLName"], team.Values["Members"]));
        Assert.Contains("The board", (string[])undone.StoredOtherwise!["Members"].Asked!);
        Assert.DoesNotContain("The board", (string[])undone.StoredOtherwise["Members"].Stored);
    }

    /// <summary>A move or a delete that Outlook answered with an error, after which the contact was seen where it was.</summary>
    [Theory]
    [InlineData("move")]
    [InlineData("delete")]
    public void AMoveThatOutlookRefuses_LeavesTheContactWhereItWas_AndSaysSo(string action)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ContactChangeRequest asked = action == "move" ? Move(ana, "Contacts/Suppliers") : Entry(action, ana);
        _contacts.Fails = (member, nth) => member == Moving && nth == 1 ? new("NotMoved:COMException 0x80004004") : null;

        ContactChangesOutcome refused = Change(asked);

        ContactChangeView entry = Assert.Single(refused.Entries);
        Assert.Equal((false, "unchanged", null), (entry.Done, entry.Outcome, refused.Run));
        Assert.StartsWith("Not done: Outlook answered with an error (COMException 0x80004004). The contact is still in 'Contacts (Work)', as it was", entry.Error, StringComparison.Ordinal);
        Assert.Equal("Ana Example", _contacts.NamesIn());

        // As the answer says, the same call can be sent again.
        Assert.Equal(1, Change(asked).Done);
    }

    [Fact]
    public void AMoveToAnotherMailboxThatWasDoneByHalf_NamesBothPlaces_AndTheUndoTellsOfTheCopyToo()
    {
        ComContactFolder home = _contacts.AddFolder("Home");
        FakeContacts.Contact ana = Add("Ana Example");
        ContactChangeRequest asked = new() { Action = "move", Id = ana.EntryId, Mark = MarkOf(ana), FolderId = TestFolders.FolderId("Home", "Contacts") };
        _contacts.Fails = (member, _) =>
        {
            if (member != Moving)
            {
                return null;
            }

            _contacts.Add(home, "FullName", "Ana Example");
            return new("InBothMailboxes:COMException 0x80004005");
        };

        ContactChangesOutcome half = Change(asked, Entry("delete", ana));

        Assert.Equal(("unknown", 0), (half.Entries[0].Outcome, half.Done));
        Assert.StartsWith("Done by half: Outlook answered with an error (COMException 0x80004005). The contact is still in 'Contacts (Work)', as it was", half.Entries[0].Error, StringComparison.Ordinal);
        Assert.Contains("a copy of it is in 'Contacts (Home)' as well. Neither was deleted", half.Entries[0].Error, StringComparison.Ordinal);
        Assert.Equal("Entry 2 was not attempted, because the run stopped at entry 1.", half.NotAttempted);

        ContactChangeView undone = Assert.Single(_service.UndoContactChanges(half.Run!).Entries);
        Assert.False(undone.Done);
        Assert.Equal(
            "It is as it was before this run, so there was nothing to put back. A copy of it can be in 'Contacts (Home)': look there.", undone.Error);
        Assert.Equal(("Ana Example", "Ana Example"), (_contacts.NamesIn(), _contacts.NamesIn("Home")));
    }

    /// <summary>It was written and could not be read back, so the journal has no more than the id it got.</summary>
    [Theory]
    [InlineData("create")]
    [InlineData("move")]
    [InlineData("delete")]
    public void AWriteThatDidNotReadBack_IsUndoneByTheIdItGave(string action)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        string before = Everything();
        _contacts.Fails = (member, nth) => member is Creating or Moving && nth == 1 ? new("WrittenUnreadable:0x80004005", AfterTheWork: true) : null;
        ContactChangesOutcome done = Change(action switch
        {
            "create" => new ContactChangeRequest { Action = action, FolderId = FolderId("Contacts/Suppliers"), Fields = Fields(("FullName", "Dee Example")) },
            "move" => Move(ana, "Contacts/Suppliers"),
            _ => Entry(action, ana),
        });
        Assert.Equal("applied", done.Entries[0].Outcome);
        _contacts.Fails = null;
        _service.Dispose();
        _service = NewService();

        ContactChangeView undone = Assert.Single(Undo(done.Run!, 1).Entries);
        Assert.Null(undone.MadeAgain);
        Assert.Equal(before + (action == "create" ? "\nDeleted Items: FullName=Dee Example" : string.Empty), Everything());
    }

    [Fact]
    public void AContactThatWasMadeAgain_AndDidNotReadBack_IsUndoneByItsId()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ContactChangesOutcome done = Change(Entry("delete", ana));
        _contacts.All.Clear();
        _contacts.Fails = (member, _) => member == nameof(IOutlookSession.TryRestoreContact) ? new("WrittenUnreadable:0x80004005", AfterTheWork: true) : null;
        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);
        Assert.Equal("applied", undone.Entries[0].Outcome);
        Assert.Equal("Ana Example", _contacts.NamesIn());
        Undo(undone.Run!, 1);
        Assert.Equal("Ana Example", _contacts.NamesIn(path: null));
    }

    [Fact]
    public void AContactThatWasChangedAfterTheRun_IsLeftAndNamed_AndTheOthersGoBack()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        ContactChangesOutcome done = Change(
            Entry("change", bo, ("JobTitle", "Planner")), Entry("change", ana, ("JobTitle", "Planner")), Move(ana, "Contacts/Suppliers"));
        _contacts.Touch(ana, "HomeTelephoneNumber", "020 7946 0018");

        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);

        Assert.Equal(1, undone.Done);
        Assert.Contains("changed after this run", undone.Entries[0].Error, StringComparison.Ordinal);
        Assert.Equal("Ana Example", undone.Entries[0].Contact);
        Assert.Contains("A later change of this contact", undone.Entries[1].Error, StringComparison.Ordinal);
        Assert.True(undone.Entries[2].Done);
        Assert.False(bo.Values.ContainsKey("JobTitle"));
        Assert.Equal("Planner", ana.Values["JobTitle"]);
        Assert.Equal("Ana Example", _contacts.NamesIn(path: "Contacts/Suppliers"));

        // What is left can still be undone, once it is again as the run left it; what was undone is not done again.
        ana.Values.Remove("HomeTelephoneNumber");
        ContactUndoOutcome rest = _service.UndoContactChanges(done.Run!);
        Assert.Equal(2, rest.Done);
        Assert.Contains("undone already", rest.Entries[2].Error, StringComparison.Ordinal);
        Assert.Equal("Ana Example, Bo Example", _contacts.NamesIn());
    }

    [Theory]
    [InlineData("delete")]
    [InlineData("move")]
    public void AContactThatIsGone_IsMadeAgainFromItsCopy(string action)
    {
        FakeContacts.Contact ana = Add("Ana Example", "Body", "notes");
        string text = ana.Text;
        ContactChangesOutcome done = Change(
            Entry("change", ana, ("JobTitle", "Planner")), action == "move" ? Move(ana, "Contacts/Suppliers") : Entry(action, ana));
        _contacts.All.Remove(ana);

        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);
        Assert.Equal(2, undone.Done);
        Assert.True(undone.Entries[0].MadeAgain);
        Assert.Null(undone.Entries[1].MadeAgain);

        // A delete left it in Deleted Items, and it is not there any more. One that was moved can have been deleted since.
        Assert.Equal(action == "move", undone.Entries[0].Error?.Contains("can still be in Deleted Items: look there", StringComparison.Ordinal) == true);
        FakeContacts.Contact again = Assert.Single(_contacts.All);
        Assert.Equal(text, again.Text);
        Assert.Equal(_folder, again.Folder);

        // The undo undone: the one that was made goes to Deleted Items.
        Assert.Equal(2, _service.UndoContactChanges(undone.Run!).Done);
        Assert.Equal(string.Empty, _contacts.NamesIn());
        Assert.Equal("Ana Example", _contacts.NamesIn(path: null));
    }

    [Fact]
    public void APictureWhoseNameEndsInAWideSpace_IsTheOneTaken()
    {
        string plain = Picture();
        string wide = plain + "\u3000";
        File.Copy(plain, wide);

        Assert.Equal(1, Change(Entry("change", Add("Ana Example"), ("Photo", " " + wide + "\r\n"))).Done);

        Assert.Equal(wide, _contacts.Given[^1]["Photo"]);
    }

    /// <summary>The server ended in the middle of an entry: its first line is there, and what became of it is not.</summary>
    [Theory]
    [InlineData("create", true)]
    [InlineData("change", true)]
    [InlineData("change", false)]
    [InlineData("move", true)]
    [InlineData("move", false)]
    [InlineData("delete", true)]
    [InlineData("delete", false)]
    public void ARunThatWasCutOff_IsUndoneAsFarAsItWent(string action, bool written)
    {
        FakeContacts.Contact ana = Add("Ana Example", "Body", "notes");
        FakeContacts.Contact bo = Add("Bo Example");
        string before = Everything();
        if (!written)
        {
            // It ends before the write, so the contact stays as it was.
            _contacts.Fails = (member, nth) => (member is Changing or Moving) && nth == 2 ? new("NotWritten:0x80004005") : null;
        }

        ContactChangeRequest second = action switch
        {
            "create" => new ContactChangeRequest { Action = action, FolderId = FolderId("Contacts/Suppliers"), Fields = Fields(("FullName", "Dee Example")) },
            "change" => Entry(action, bo, ("JobTitle", "Planner"), ("Body", "new notes")),
            "move" => Move(bo, "Contacts/Suppliers"),
            _ => Entry(action, bo),
        };
        ContactChangeRequest first = action == "change" ? Entry("change", ana, ("JobTitle", "Planner")) : Entry("delete", ana);
        ContactChangesOutcome done = Change(first, second);
        Assert.Equal(written ? 2 : 1, done.Done);

        _contacts.Fails = null;
        string run = done.Run!;
        CutOffTheLastLine(run);
        _service.Dispose();
        _service = NewService();
        Assert.Equal(1, Assert.Single(_service.ListContactRuns().Runs, r => r.Run == run).NotKnown);

        ContactUndoOutcome undone = _service.UndoContactChanges(run);

        Assert.True(undone.Entries[1].Done);
        if (action == "create")
        {
            // Nobody knows its id, so it is left to the user, with the place to look.
            Assert.False(undone.Entries[0].Done);
            Assert.Contains("Contacts/Suppliers", undone.Entries[0].Error, StringComparison.Ordinal);
            Assert.Equal("Dee Example", _contacts.NamesIn(path: "Contacts/Suppliers"));
            return;
        }

        if (action == "move" && written)
        {
            // It has another id now, and the one in the other folder can be it, so none is made.
            Assert.False(undone.Entries[0].Done);
            Assert.StartsWith("Where the run left it is not known. A contact of the same name is in 'Contacts/Suppliers (Work)' and can be this one", undone.Entries[0].Error, StringComparison.Ordinal);
            Assert.Equal(("Ana Example", "Bo Example"), (_contacts.NamesIn(), _contacts.NamesIn(path: "Contacts/Suppliers")));
            return;
        }

        Assert.Equal(written, undone.Entries[0].Done);
        Assert.Equal("Ana Example, Bo Example", _contacts.NamesIn());
        if (action == "change" || !written)
        {
            Assert.Equal(before, Everything());
        }
        else
        {
            // It has another id now and is in no contacts folder, so it is made again, and the answer says where the first one may be.
            Assert.True(undone.Entries[0].MadeAgain);
            Assert.Contains("Deleted Items", undone.Entries[0].Error, StringComparison.Ordinal);
        }
    }

    // ------------------------------------------------------------------ what an undo does not know, it does not write

    /// <summary>After a write that did not read back, or a server that ended, no line says what the run left. What was asked is not all there is to compare.</summary>
    [Fact]
    public void WhatSomebodyChangedSince_IsLeft_AlsoWhereTheRunDoesNotSayWhatItLeft()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        string change = Change(Entry("change", ana, ("JobTitle", "Planner"))).Run!;
        CutOffTheLastLine(change);
        _contacts.Fails = (member, _) => member == Creating ? new("WrittenUnreadable:0x80004005", AfterTheWork: true) : null;
        string create = Change(Create("Dee Example")).Run!;
        _contacts.Fails = null;
        FakeContacts.Contact dee = _contacts.All[^1];
        _contacts.Touch(ana, "HomeTelephoneNumber", "020 7946 0018");
        _contacts.Touch(dee, "HomeTelephoneNumber", "020 7946 0018");

        NotUndone(change, "It was changed after this run");
        NotUndone(create, "It was changed after this run");
        Assert.Equal("Planner", ana.Values["JobTitle"]);
        Assert.Equal("Ana Example, Dee Example", _contacts.NamesIn());

        ana.Values.Remove("HomeTelephoneNumber");
        dee.Values.Remove("HomeTelephoneNumber");
        Undo(change, 1);
        Undo(create, 1);
        Assert.Equal("Ana Example", _contacts.NamesIn());
        Assert.False(ana.Values.ContainsKey("JobTitle"));
    }

    /// <summary>What Outlook works out from a field that was set is the run's own, and no later change.</summary>
    [Fact]
    public void WhatOutlookMadeOfAValue_DoesNotKeepARunThatWasCutOffFromBeingUndone()
    {
        FakeContacts.Contact ana = Add("Ana Example", "LastName", "Example", "FileAs", "Example, Ana");
        _contacts.OnSet = (name, values) =>
        {
            if (name == "FullName")
            {
                values["LastName"] = values[name].Split(' ')[^1];
                values["FileAs"] = values["LastName"] + ", Ana";
            }
        };
        string before = Everything();
        string run = Change(Entry("change", ana, ("FullName", "Ana Other"))).Run!;
        CutOffTheLastLine(run);
        Undo(run, 1);
        Assert.Equal(before, Everything());
    }

    [Fact]
    public void AFieldOutlookDoesNotGive_CanHaveBeenChanged_SoTheContactIsLeftUntilItReads()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        string change = Change(Entry("change", ana, ("JobTitle", "Planner"))).Run!;
        string create = Change(Create("Dee Example")).Run!;
        FakeContacts.Contact dee = _contacts.All[^1];
        foreach ((FakeContacts.Contact contact, string field) in new[] { (ana, "JobTitle"), (dee, "HomeTelephoneNumber") })
        {
            _contacts.Touch(contact, field, "by a person");
            contact.Unread.Add(field);
        }

        NotUndone(change, "Outlook did not give all of it (JobTitle), so whether it was changed after this run is not known");
        NotUndone(create, "Outlook did not give all of it (HomeTelephoneNumber)");
        Assert.Equal("by a person", ana.Values["JobTitle"]);
        Assert.Equal("Ana Example, Dee Example", _contacts.NamesIn());

        ana.Unread.Clear();
        NotUndone(change, "It was changed after this run");
        ana.Values["JobTitle"] = "Planner";
        Undo(change, 1);
    }

    /// <summary>A later run or its undo gives a contact another id, and the runs say which.</summary>
    [Fact]
    public void AContactThatLaterRunsMoved_IsFollowed_AndNotMadeASecondTime()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        string before = Everything();
        string first = Change(Move(ana, "Contacts/Suppliers")).Run!;
        string second = Change(Entry("delete", ana)).Run!;

        NotUndone(first, "It was changed after this run");
        Undo(second, 1);
        Undo(first, 1);
        Assert.Equal(before, Everything());

        // Also one that was made again on the way, and one that was moved by its entry after that of the contact it was made with.
        first = Change(Move(ana, "Contacts/Suppliers")).Run!;
        second = Change(Entry("delete", ana)).Run!;
        _contacts.All.Clear();
        Assert.True(Assert.Single(Undo(second, 1).Entries).MadeAgain);
        Assert.Null(Assert.Single(Undo(first, 1).Entries).MadeAgain);
        Assert.Equal(before, Everything());
    }

    [Fact]
    public void AnUndoThatGotNoAnswer_IsNotDoneTwiceByTheNext()
    {
        string run = Change(Entry("delete", Add("Ana Example"))).Run!;
        _contacts.Fails = (member, nth) => member == Moving && nth == 2 ? new(Exception: new TimeoutException("no answer"), AfterTheWork: true) : null;
        Assert.Equal("unknown", Assert.Single(_service.UndoContactChanges(run).Entries).Outcome);

        string why = NotUndone(run, "A contact of the same name is in 'Contacts (Work)' and can be this one, so it was not made again");
        Assert.Contains(ContactCopyFolder.OfRun(run) + @"\0001.msg", why, StringComparison.Ordinal);
        Assert.Equal("Ana Example", Assert.Single(_contacts.All).Values["FullName"]);
    }

    [Fact]
    public void AContactThatAPersonMoved_IsNotMadeASecondTime_WhereverItIsNow()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        ComContactFolder home = _contacts.AddFolder("Home");
        string run = Change(Move(ana, "Contacts/Suppliers")).Run!;
        foreach ((ComContactFolder folder, string place) in new[] { (_folder, "Contacts (Work)"), (home, "Contacts (Home)") })
        {
            _contacts.Drag(ana, folder);
            NotUndone(run, "It was moved or deleted after this run. A contact of the same name is in '" + place + "' and can be this one");
            Assert.Equal(ana, Assert.Single(_contacts.All));
        }

        // Where its own mailbox is not read whole it can be there. What another one does not give says nothing about it.
        _contacts.All.Clear();
        _contacts.NotRead.Add(new ComNotRead("Work", "Contacts/Suppliers", "it did not open"));
        NotUndone(run, "Outlook did not give every contact of 'Work' now, and it can be there");
        Assert.Empty(_contacts.All);
        _contacts.NotRead.Clear();
        _contacts.NotRead.Add(new ComNotRead("Archive", null, "it did not open"));
        Assert.True(Assert.Single(_service.UndoContactChanges(run).Entries).MadeAgain);
        Assert.Equal("Ana Example", _contacts.NamesIn());
    }

    [Fact]
    public void AContactThatWasMadeAgain_IsNotMadeTwice_WhenTheJournalOfThatUndoDoesNotRead()
    {
        string run = Change(Entry("delete", Add("Ana Example"))).Run!;
        _contacts.All.Clear();
        string undo = Undo(run, 1).Run!;
        using (new FileStream(Path.Combine(ContactCopyFolder.OfRun(undo), "journal.jsonl"), FileMode.Open, FileAccess.Read, FileShare.None))
        {
            NotUndone(run, "The notes of 1 other run(s) could not be read now, and one of them can have put it back");
        }

        Assert.Equal("Ana Example", Assert.Single(_contacts.All).Values["FullName"]);
        Assert.Contains(undo, Assert.Throws<OperationOutcomeException>(() => _service.UndoContactChanges(run)).Message, StringComparison.Ordinal);
    }

    /// <summary>A birthday that Outlook lost on the way is not set again by the move back.</summary>
    [Fact]
    public void WhatTheMoveLost_IsNamedByItsUndo()
    {
        FakeContacts.Contact ana = Add("Ana Example", "Birthday", "1980-04-12");
        _contacts.Fails = (member, _) =>
        {
            if (member == Moving)
            {
                ana.Values.Remove("Birthday");
            }

            return null;
        };
        string run = Change(Move(ana, "Contacts/Suppliers")).Run!;

        ContactChangeView undone = Assert.Single(Undo(run, 1).Entries);

        Assert.Equal("Ana Example", _contacts.NamesIn());
        ContactStoredView lost = Assert.Single(undone.StoredOtherwise!).Value;
        Assert.Equal(("1980-04-12", string.Empty), (lost.Asked, lost.Stored));
    }

    /// <summary>Whichever call fails while a run is undone, a next undo brings the rest back, and no contact is lost on the way.</summary>
    [Theory]
    [InlineData(Copying, 1)]
    [InlineData(Copying, 2)]
    [InlineData(Moving, 1)]
    [InlineData(Changing, 1)]
    public void AnUndoThatFailsHalfWay_IsFinishedByTheNext(string member, int nth)
    {
        FakeContacts.Contact ana = Add("Ana Example");
        Add("Bo Example");
        string before = Everything();
        ContactChangesOutcome done = Change(Entry("change", ana, ("JobTitle", "Planner")), Entry("delete", ana));
        int already = _contacts.Calls.Count(c => c == member);
        _contacts.Fails = (called, n) => called == member && n == already + nth ? new("NotWritten:0x80004005") : null;

        ContactUndoOutcome first = _service.UndoContactChanges(done.Run!);
        Assert.InRange(first.Done, 0, 1);
        Assert.Equal(2, _contacts.All.Count);

        ContactUndoOutcome second = _service.UndoContactChanges(done.Run!);
        Assert.Equal(2, first.Done + second.Done);
        Assert.Equal(before, Everything());
    }

    [Fact]
    public void AnUndoStops_WhenItIsNotKnownWhatAWriteDid()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        ContactChangesOutcome done = Change(Entry("delete", ana), Entry("delete", bo));
        _contacts.Fails = (member, nth) => member == Moving && nth == 3 ? new(Exception: new TimeoutException("no answer")) : null;

        ContactUndoOutcome undone = _service.UndoContactChanges(done.Run!);

        Assert.Equal("unknown", undone.Entries[0].Outcome);
        Assert.StartsWith("Entry 1 was not attempted", undone.NotAttempted, StringComparison.Ordinal);
        Assert.NotNull(undone.Run);
        Assert.Equal(string.Empty, _contacts.NamesIn());
        Assert.Equal(2, _service.UndoContactChanges(done.Run!).Done);
        Assert.Equal("Ana Example, Bo Example", _contacts.NamesIn());
    }

    [Fact]
    public void WithoutARun_TheRunsAreListedNewestFirst_WithoutANameOfAnybody()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        string first = Change(
            new ContactChangeRequest { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", "Dee Example")) },
            Entry("change", ana, ("JobTitle", "Planner")), Entry("delete", bo)).Run!;
        _contacts.Touch(ana, "JobTitle", "Other");
        _now = _now.AddSeconds(1);
        string undo = _service.UndoContactChanges(first).Run!;
        string before = Everything();

        ContactRunsOutcome runs = _service.ListContactRuns();

        ContactRunView run = Assert.Single(runs.Runs, r => r.Run == first);
        Assert.Equal((1, 1, 0, 1), (run.Created, run.Changed, run.Moved, run.Deleted));
        Assert.Equal("part", run.Undone);
        Assert.Null(run.NotKnown);
        Assert.Equal((_now.AddSeconds(-1), DateTimeKind.Utc, "2030-05-30"), (run.WhenUtc, run.WhenUtc.Kind, run.UndoUntil));
        ContactRunView back = Assert.Single(runs.Runs, r => r.Run == undo);
        Assert.Equal(first, back.Undoes);
        Assert.Null(back.Undone);
        Assert.DoesNotContain("Example", JsonSerializer.Serialize(runs, OutlookTools.Json), StringComparison.Ordinal);
        Assert.Equal(before, Everything());

        Assert.Contains("no run", Assert.Throws<ArgumentException>(() => _service.UndoContactChanges("20200101T000000Z-abcd")).Message, StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => _service.UndoContactChanges(@"..\..\x"));
    }

    [Fact]
    public void TheListGivesTheNewestRuns_AndSaysHowManyMoreThereAre()
    {
        // So late that every other test's run is past its time and goes as this one starts.
        _now = new DateTime(2040, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        List<string> newestFirst = new() { Change(Entry("change", Add("Ana Example"), ("JobTitle", "Planner"))).Run! };
        string journal = File.ReadAllText(JournalOf(newestFirst[0]));
        void OneMore()
        {
            string run = $"{_now.AddSeconds(newestFirst.Count):yyyyMMdd'T'HHmmss'Z'}-0000";
            Directory.CreateDirectory(ContactCopyFolder.OfRun(run));
            File.WriteAllText(JournalOf(run), journal);
            newestFirst.Insert(0, run);
        }

        try
        {
            while (newestFirst.Count < MailService.ContactRunsShown)
            {
                OneMore();
            }

            ContactRunsOutcome all = _service.ListContactRuns();
            Assert.Equal(newestFirst, all.Runs.Select(r => r.Run));
            Assert.Null(all.Older);

            OneMore();
            ContactRunsOutcome newest = _service.ListContactRuns();
            Assert.Equal(newestFirst.SkipLast(1), newest.Runs.Select(r => r.Run));
            Assert.Equal(1, newest.Older);
        }
        finally
        {
            _now = _now.AddDays(ContactCopies.KeptDays + 1);
            _service.ContactCopies.RemoveOld();
        }
    }

    /// <summary>Another program can hold a journal for a moment, and a file can be one this user may not read.</summary>
    [Fact]
    public void AJournalThatCannotBeRead_IsCounted_AndTheOtherRunsAreListedAndUndone()
    {
        FakeContacts.Contact ana = Add("Ana Example");
        FakeContacts.Contact bo = Add("Bo Example");
        string held = Change(Entry("change", bo, ("JobTitle", "Planner"))).Run!;
        string other = Change(Entry("change", ana, ("JobTitle", "Planner"))).Run!;
        using (new FileStream(JournalOf(held), FileMode.Open, FileAccess.Read, FileShare.None))
        {
            ContactRunsOutcome runs = _service.ListContactRuns();

            Assert.Contains(runs.Runs, r => r.Run == other);
            Assert.DoesNotContain(runs.Runs, r => r.Run == held);
            Assert.True(runs.RunsNotRead >= 1, "the run that could not be read is not counted");
            Undo(other, 1);
            Assert.False(ana.Values.ContainsKey("JobTitle"));

            // The run that is asked for says what is wrong with it.
            Assert.ThrowsAny<IOException>(() => _service.UndoContactChanges(held));
        }

        Undo(held, 1);
        Assert.False(bo.Values.ContainsKey("JobTitle"));
    }

    // ------------------------------------------------------------------ the arguments as they come in

    [Fact]
    public void AnEntryAsAnAssistantWritesIt_IsUnderstood()
    {
        const string json = """
            {"action":"change","id":"h1","mark":"m","folder_id":"f","fields":{"FullName":"Ana","Categories":["Friends"],"Journal":true,"Spouse":null,"Mileage":12}}
            """;
        ContactChangeRequest entry = OutlookTools.ToContactChange(JsonSerializer.Deserialize<OutlookTools.ContactChangeArg>(json, OutlookTools.Json));

        Assert.Equal(("change", "h1", "m", "f"), (entry.Action, entry.Id, entry.Mark, entry.FolderId));
        Assert.Equal("Ana", entry.Fields!["FullName"]);
        Assert.Equal(new[] { "Friends" }, Assert.IsAssignableFrom<IEnumerable<string?>>(entry.Fields["Categories"]));
        Assert.Equal(true, entry.Fields["Journal"]);
        Assert.Null(entry.Fields["Spouse"]);
        Assert.False(ContactValues.TryRead(ContactFields.Find("Mileage")!, entry.Fields["Mileage"], out _, out string problem));
        Assert.Contains("quotes", problem, StringComparison.Ordinal);
        Assert.Null(OutlookTools.ToContactChange(null).Action);
    }

    // ------------------------------------------------------------------ helpers

    private MailService NewService() => new(new DirectGateway(_contacts.Session)) { ContactCopies = new ContactCopies(() => _now) };

    private FakeContacts.Contact Add(string name, params string[] fields) => _contacts.Add(_folder, new[] { "FullName", name }.Concat(fields).ToArray());

    private static string FolderId(string path) => TestFolders.FolderId("Work", path);

    private string MarkOf(FakeContacts.Contact contact) => _service.ReadContacts(new[] { contact.EntryId }).Contacts[0].Mark!;

    /// <summary>A file that can be a contact's picture.</summary>
    private static string Picture()
    {
        string path = Path.Combine(ContactCopyFolder.Root, "picture-" + Guid.NewGuid().ToString("N") + ".png");
        Directory.CreateDirectory(ContactCopyFolder.Root);
        File.WriteAllBytes(path, new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0 });
        return path;
    }

    private static Dictionary<string, object?> Fields(params (string Name, object? Value)[] fields) => fields.ToDictionary(f => f.Name, f => f.Value);

    private ContactChangeRequest Entry(string action, FakeContacts.Contact contact, params (string Name, object? Value)[] fields)
    {
        return new ContactChangeRequest { Action = action, Id = contact.EntryId, Mark = MarkOf(contact), Fields = fields.Length == 0 ? null : Fields(fields) };
    }

    private ContactChangeRequest Move(FakeContacts.Contact contact, string path)
    {
        return new ContactChangeRequest { Action = "move", Id = contact.EntryId, Mark = MarkOf(contact), FolderId = FolderId(path) };
    }

    private static ContactChangeRequest Create(string name) => new() { Action = "create", FolderId = FolderId("Contacts"), Fields = Fields(("FullName", name)) };

    private ContactChangesOutcome Change(params ContactChangeRequest[] changes) => _service.ChangeContacts(changes);

    /// <summary>Asks for the undo of a run of one entry, which says why it is left and writes nothing, and gives that.</summary>
    private string NotUndone(string run, string why)
    {
        string before = Everything();
        ContactChangeView entry = Assert.Single(_service.UndoContactChanges(run).Entries);
        Assert.Equal((false, before), (entry.Done, Everything()));
        Assert.Contains(why, entry.Error, StringComparison.Ordinal);
        return entry.Error!;
    }

    private string Refused(params ContactChangeRequest[] changes)
    {
        OperationOutcomeException refused = Assert.Throws<OperationOutcomeException>(() => _service.ChangeContacts(changes));
        Assert.Equal("unchanged", refused.Outcome);
        return refused.Message;
    }

    private ContactUndoOutcome Undo(string run, int entries)
    {
        ContactUndoOutcome undone = _service.UndoContactChanges(run);
        Assert.All(undone.Entries, e => Assert.True(e.Done && e.Error == null, e.Error));
        Assert.Equal(entries, undone.Done);
        Assert.Equal(run, undone.Undid);
        return undone;
    }

    private static Exception? Exception(string? kind)
    {
        return kind switch
        {
            "COM" => new COMException("a text of Outlook's", unchecked((int)0x80004005)),
            "timeout" => new TimeoutException("no answer"),
            "busy" => new OutlookBusyException("Outlook has another request", null, 0),
            _ => null,
        };
    }

    private static string JournalOf(string run) => Path.Combine(ContactCopyFolder.OfRun(run), "journal.jsonl");

    /// <summary>Takes the last line off the journal of a run.</summary>
    private static void CutOffTheLastLine(string run)
    {
        string journal = JournalOf(run);
        string[] lines = File.ReadAllLines(journal);
        Assert.Contains("\"outcome\"", lines[^1], StringComparison.Ordinal);

        // Half of it, as a PC that loses its power leaves it.
        File.WriteAllText(journal, string.Join("\n", lines[..^1]) + "\n" + lines[^1][..(lines[^1].Length / 2)]);
    }

    /// <summary>Every contact with its folder and values.</summary>
    private string Everything()
    {
        return string.Join("\n", _contacts.All
            .OrderBy(c => c.Folder.Path, StringComparer.Ordinal).ThenBy(c => c.Text, StringComparer.Ordinal)
            .Select(c => c.Folder.Path + ": " + c.Text));
    }
}
