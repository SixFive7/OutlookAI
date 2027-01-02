// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.T2.LiveContactSamples;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The contact tools over two mailboxes. A guest with data files has a second made-up mailbox in which a test may write
/// contacts. On the Exchange machine the second mailbox is a real one, so nothing here runs there.
/// </summary>
public sealed partial class LiveContactToolsTests
{
    /// <summary>The second made-up mailbox.</summary>
    private string Other => Assert.Single(Look(contacts => contacts.WritableStores()), s => s != Hub);

    /// <summary>How many more appointments the calendar of each of the two holds than before the test.</summary>
    private (int Hub, int Other) DaysMore() => (Held(Hub).Days - _held[Hub].Days, Held(Other).Days - _held[Other].Days);

    [Fact]
    [Trait("Requires", "PstStore")]
    public void AFullContact_GoesToAnotherMailboxAndBack_WithNothingLost()
    {
        Look(contacts => Samples.MakeFull(contacts, Hub, ("Birthday", "1980-04-12"), ("Anniversary", "2005-06-18")));
        FullContact before = Assert.Single(Own());
        string id = Row(string.Empty).Id;
        string there = ContactsFolder(Other);
        FullContact InOnePlace(string folder)
        {
            FullContact own = Assert.Single(Own());
            Assert.Equal(folder, Id(own.FolderId));
            Assert.Empty(before.DifferentBesideTheFields(own));
            return own;
        }

        ContactView old = Read(id);
        ContactChangesOutcome moved = Change(Entry("move", old, folder: there));
        ContactChangeView told = moved.Entries[0];
        Assert.Equal((there, null, null), (told.FolderId, told.StoredOtherwise, told.FilledIn));
        Same(before.Contact.Values, InOnePlace(there).Contact.Values);

        // The id in the answer leads to it, and so does the one from before; the mark is the one to go on with.
        Assert.Equal((there, told.Mark), (Read(told.Id!).FolderId, Read(told.Id!).Mark));
        Assert.Equal(told.Mark, Read(id).Mark);
        _ = Undo(moved);
        AsBefore(before, InOnePlace(ContactsFolder()));

        // Once more, and there somebody else changes it: with the mark from before that, nothing is written.
        told = Change(Entry("move", Read(id), folder: there)).Entries[0];
        Look(contacts => contacts.Change(Other, InOnePlace(there).Contact.EntryId, i => LiveContacts.SetProperty(i, "JobTitle", "Typed by a person")));
        OperationOutcomeException refused = Assert.Throws<OperationOutcomeException>(() => Service.ChangeContacts(new[]
        {
            new ContactChangeRequest { Action = "move", Id = told.Id, Mark = told.Mark, FolderId = ContactsFolder() },
        }));
        Assert.Contains("The contact was changed after this mark.", refused.Message, StringComparison.Ordinal);
        Assert.Equal("Typed by a person", InOnePlace(there).Contact.Values["JobTitle"]);

        _ = Change(Entry("move", Read(told.Id!), folder: ContactsFolder()));
        Dictionary<string, string> last = new(before.Contact.Values) { ["JobTitle"] = "Typed by a person" };
        Same(last, InOnePlace(ContactsFolder()).Contact.Values);
    }

    [Fact]
    [Trait("Requires", "PstStore")]
    public void AContactThatIsGoneForGood_IsMadeAgainInTheMailboxItCameFrom()
    {
        Look(contacts => Samples.MakeFull(contacts, Hub, ("Birthday", "1980-04-12")));
        FullContact before = Assert.Single(Own());
        ContactChangesOutcome moved = Change(Entry("move", Read(Row(string.Empty).Id), folder: ContactsFolder(Other)));

        // Once to Deleted Items, and once out of that.
        for (int n = 0; n < 2; n++)
        {
            _ = LiveOutlookTestMailer.DeleteItemByEntryId(Other, Assert.Single(Own()).Contact.EntryId, Marker);
        }

        Assert.Empty(Own());

        ContactChangeView again = Undo(moved).Entries[0];
        Assert.True(again.MadeAgain);
        Assert.Contains("can still be in Deleted Items: look there", again.Error, StringComparison.Ordinal);
        AsBefore(before, Assert.Single(Own()));
        Assert.Equal(_held[Hub].Days + 1, Held(Hub).Days);
    }

    /// <summary>A group holds the names and addresses of its members and not the contacts, so nothing that happens to one of them reaches it.</summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    public void AGroupWithAContactAsMember_GoesToAnotherMailboxAndBack_AndKeepsItsMembers()
    {
        Look(contacts =>
        {
            _ = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com")));
            return contacts.Create(
                Hub,
                Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "berta@example.com"), ("Categories", "One")),
                beforeSave: group =>
                {
                    using ComScope com = new();
                    ((dynamic)group).AddMember(com.Keep(contacts.FromTheAddressBook()));
                    LiveContactSamples.FormatNotes(group);
                });
        });
        FullContact TheGroup() => Assert.Single(Own(), c => c.Contact.Values.ContainsKey(ContactFields.GroupName));
        FullContact before = TheGroup();
        string there = ContactsFolder(Other);
        void SameGroup(string folder)
        {
            FullContact now = TheGroup();
            Assert.Equal(folder, Id(now.FolderId));
            Same(before.Contact.Values, now.Contact.Values);
            Assert.DoesNotContain(before.DifferentBesideTheFields(now), d => !d.StartsWith(FullContact.NotesHash, StringComparison.Ordinal));
        }

        string[] members = (string[])Read(Row("voorbeelden").Id).Fields![ContactFields.Members];
        Assert.Equal(2, members.Length);
        Assert.Contains(members, m => m.Contains("Anna Voorbeeld", StringComparison.Ordinal) && m.Contains("anna@example.com", StringComparison.Ordinal));

        ContactChangesOutcome moved = Change(Entry("move", Read(Row("voorbeelden").Id), folder: there));
        Assert.Equal((there, null, null), (moved.Entries[0].FolderId, moved.Entries[0].StoredOtherwise, moved.Entries[0].FilledIn));
        SameGroup(there);

        // The member gets another address, goes to the other mailbox as well, and is deleted there.
        string anna = Row("anna").Id;
        _ = Change(Entry("change", Read(anna), new Dictionary<string, object?> { ["Email1Address"] = "anna.new@example.com" }));
        SameGroup(there);
        _ = Change(Entry("move", Read(anna), folder: there));
        SameGroup(there);
        _ = Change(Entry("delete", Read(Row("anna").Id)));
        SameGroup(there);

        _ = Undo(moved);
        SameGroup(ContactsFolder());
        AsBefore(before, TheGroup());
    }

    [Fact]
    [Trait("Requires", "PstStore")]
    public void ABirthday_IsInTheCalendarOfTheMailboxItsContactIsIn_AndInNoOther()
    {
        string mine = ContactsFolder();
        string there = ContactsFolder(Other);
        Dictionary<string, object?> dated = new()
        {
            ["FullName"] = "Anna Voorbeeld", ["Suffix"] = Tag, ["Birthday"] = "1980-04-12", ["Anniversary"] = "2005-06-18",
        };
        ContactChangesOutcome made = Change(new ContactChangeRequest { Action = "create", FolderId = mine, Fields = dated });
        Assert.Equal((2, 0), DaysMore());
        FullContact before = Assert.Single(Own());

        // Moved and changed there in one call: what Outlook made of the days is in that calendar, and it follows the change.
        string id = made.Entries[0].Id!;
        ContactChangesOutcome moved = Change(Entry("move", Read(id), folder: there));
        Assert.Null(moved.Entries[0].StoredOtherwise);
        Same(before.Contact.Values, Assert.Single(Own()).Contact.Values);
        Assert.Equal((0, 2), DaysMore());
        ContactChangesOutcome changed = Change(Entry("change", Read(moved.Entries[0].Id!), new Dictionary<string, object?> { ["Birthday"] = "1981-05-13", ["Anniversary"] = string.Empty }));
        Assert.Equal((0, 1), DaysMore());
        Assert.Equal(new DateTime(1981, 5, 13), Look(contacts =>
        {
            TestContactItem own = contacts.Contacts().Single();
            TestContactItem birthday = contacts.With(own.Store, own.EntryId, i => contacts.LinkedAppointment(i, LiveContacts.BirthdayLink))!;
            Assert.Equal(Other, birthday.Store);
            return contacts.With(birthday.Store, birthday.EntryId, i => (DateTime)LiveContacts.GetProperty(i, "Start")!);
        }));

        _ = Undo(changed);
        Assert.Equal((0, 2), DaysMore());
        _ = Undo(moved);
        Assert.Equal((2, 0), DaysMore());
        AsBefore(before, Assert.Single(Own()));

        // A delete leaves them, unless they are emptied first, and an undo of that sets them again.
        _ = Change(Entry("move", Read(id), folder: there));
        ContactView read = Read(id);
        ContactChangesOutcome deleted = Change(
            Entry("change", read, new Dictionary<string, object?> { ["Birthday"] = string.Empty, ["Anniversary"] = string.Empty }), Entry("delete", read));
        Assert.Equal((0, 0), DaysMore());
        _ = Undo(deleted);
        Assert.Equal((0, 2), DaysMore());
        Same(before.Contact.Values, Assert.Single(Own()).Contact.Values);
        _ = Change(Entry("move", Read(id), folder: mine), Entry("delete", Read(id)));
        Assert.Equal((2, 0), DaysMore());
    }

    /// <summary>
    /// Outlook leaves the birthday where it was when a person moves a contact, and one that was set after the contact's first save it
    /// makes anew in the mailbox the contact is moved out of next. That one goes along; what the person's own move left is not touched.
    /// </summary>
    [Theory]
    [Trait("Requires", "PstStore")]
    [InlineData(false, 1)]
    [InlineData(true, 2)]
    public void AContactThatAPersonMoved_LeavesNoBirthdayInTheMailboxAToolMovesItOutOf(bool later, int inTheHub)
    {
        Look(contacts =>
        {
            string made = contacts.Create(Hub, later ? Values(("FullName", "Anna Voorbeeld")) : Values(("FullName", "Anna Voorbeeld"), ("Birthday", "1980-04-12")));
            if (later)
            {
                _ = contacts.Change(Hub, made, i => LiveContacts.SetProperty(i, "Birthday", new DateTime(1980, 4, 12)));
            }

            return contacts.Move(Hub, made, Other, contacts.DefaultFolderId(Other, LiveContacts.ContactsFolder)!);
        });
        Assert.Equal((1, 0), DaysMore());
        _ = Change(Entry("move", Read(Row(string.Empty).Id), folder: ContactsFolder()));
        Assert.Equal((inTheHub, 0), DaysMore());
    }

    /// <summary>An add-in can refuse a move, and the folder can go while it is on its way.</summary>
    [Fact]
    [Trait("Requires", "PstStore")]
    public void AMoveToAnotherMailboxThatOutlookRefuses_LeavesTheContactInOnePlace_AndTheAnswerSaysWhere()
    {
        Look(contacts => Samples.MakeFull(contacts, Hub));
        FullContact before = Assert.Single(Own());
        ContactView read = Read(Row(string.Empty).Id);
        string mine = "Contacts (" + Hub + ")";
        string mineHex = Look(contacts => contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!);
        string mineStore = Look(contacts => contacts.StoreId(Hub));

        void Refused(ContactChangesOutcome answer)
        {
            ContactChangeView told = Assert.Single(answer.Entries);
            _output.WriteLine(told.Action + ": " + told.Error);
            Assert.Equal((false, MutationOutcome.Unchanged, null), (told.Done, told.Outcome, answer.Run));
            Assert.Contains("The contact is still in '" + mine + "', as it was", told.Error, StringComparison.Ordinal);
            FullContact still = Assert.Single(Own());
            AsBefore(before, still);
            Assert.Equal((before.Contact.EntryId, before.Contact.MarkUtc), (still.Contact.EntryId, still.Contact.MarkUtc));
        }

        ContactChangeRequest move = Entry("move", read, folder: ContactsFolder(Other));
        using (MovesRefused refused = new(mineHex, mineStore))
        {
            Refused(Service.ChangeContacts(new[] { move }));
            Refused(Service.ChangeContacts(new[] { Entry("delete", read) }));
            Assert.Equal(2, refused.Times);
        }

        string gone = Look(contacts => contacts.MakeFolder(Other, "Gone"));
        ContactChangesOutcome late = Look(contacts =>
        {
            using MovesRefused watched = new(mineHex, mineStore, session =>
            {
                contacts.Through(session).RemoveFolder(Other, gone);
                return false;
            });
            return Service.ChangeContacts(new[] { Entry("move", read, folder: Id(gone)) });
        });
        Refused(late);

        // The same call, once nothing is in its way.
        _ = Change(move);
        Assert.Equal(ContactsFolder(Other), Id(Assert.Single(Own()).FolderId));
    }
}
