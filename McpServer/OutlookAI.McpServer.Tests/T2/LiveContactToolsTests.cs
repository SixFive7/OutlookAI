// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T2.LiveContactSamples;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The contact tools on a real Outlook: what they read and write is held against what <see cref="LiveContacts"/> reads by
/// itself. Each test but the last goes to the service in this process; the last goes to the server over its own wire.
/// <para>
/// What keeps the mailbox safe: every contact is made in the hub, with the tag and the run's marker in its suffix, a group
/// with both in its name, and is removed for good after its test. Only on a guest with data files does a contact get a
/// birthday, or go to the second made-up mailbox and back. The copies that the tools made before they wrote are removed too:
/// only the folders of these tests' own runs, by name.
/// </para>
/// </summary>
[Collection(LiveCollections.Contacts)]
[Trait("Category", "Live")]
public sealed partial class LiveContactToolsTests : IDisposable
{
    private readonly LiveContactFixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _copies = new();
    private readonly Dictionary<string, (int Contacts, int Deleted, int Days)> _held;

    public LiveContactToolsTests(LiveContactFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
        _fixture.Begin();
        _held = HeldAnywhere();
    }

    private MailService Service => _fixture.Service;

    private LiveContactSamples Samples => _fixture.Samples;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.Marker;

    private string Tag => LiveContactRules.TagAndMarker(Marker);

    public void Dispose()
    {
        int left = LiveContacts.RemoveAll(_fixture.Settings, Marker);
        _copies.ForEach(ScratchFiles.TryDeleteTree);
        Assert.Equal(0, left);
        Assert.DoesNotContain(_copies, Directory.Exists);

        // What a test made without its tag, the cleanup leaves and nothing else would show.
        Assert.Equal(_held, HeldAnywhere());
    }

    // ------------------------------------------------------------------ the tests

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void EveryField_IsCreatedListedAndRead_AsOutlookHoldsIt()
    {
        Dictionary<string, object?> asked = Filled().ToDictionary(f => f.Key, f => ContactFields.Find(f.Key)!.Kind switch
        {
            ContactFieldKind.List => f.Value.Split(", "),
            ContactFieldKind.YesNo => true,
            _ => (object?)f.Value.Replace("\r\n", "\n", StringComparison.Ordinal),
        });
        asked["Suffix"] = Tag;
        asked["MobileTelephoneNumber"] = "+44 (0)20 7946 0123";
        if (_fixture.Settings.MachineProfile == LiveMachineProfile.Portable)
        {
            asked["Birthday"] = "1980-04-12";
            asked["Anniversary"] = "2005-06-18";
        }

        string contactsFolder = ContactsFolder();
        Assert.True(ListsEmpty(contactsFolder), "The list has no line for the hub's Contacts.");
        ContactChangesOutcome made = Change(new ContactChangeRequest { Action = "create", FolderId = contactsFolder, Fields = asked });

        FullContact held = Assert.Single(Own());
        ContactView read = Read(made.Entries[0].Id!);
        Assert.Null(read.NotesHaveFormatting);
        Same(Expected(new Dictionary<string, string>(), asked, made.Entries[0]), held.Contact.Values);
        Same(read.Fields!, held.Contact.Values);
        Assert.Equal(contactsFolder, read.FolderId);
        Assert.Equal(contactsFolder, Id(held.FolderId));
        Assert.Equal(held.Contact.MarkUtc!.Value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture), read.Mark![..19]);
        Assert.Equal(read.Mark, made.Entries[0].Mark);

        // By a word with other accents and capitals, and by the number as somebody else would write it.
        ContactRowView row = Row("VÓÓRBEELD (20) 7946-0123");
        Assert.Equal(read.Mark, row.Mark);
        Same(row.Fields, held.Contact.Values.Where(v => ContactFields.Find(v.Key)!.Listed));
        Assert.Equal(0, Service.ListContacts(Marker + " 020 7946 0999").Matched);

        // The undo takes the birthday out of the calendar too, and the undo of that brings it back.
        int days = Held(Hub).Days;
        Assert.Equal(_held[Hub].Days + (asked.ContainsKey("Birthday") ? 2 : 0), days);
        ContactUndoOutcome undone = Undo(made);
        Assert.Equal(0, Service.ListContacts(Marker).Matched);
        Assert.Equal(_held[Hub].Days, Held(Hub).Days);
        ContactRunView run = Assert.Single(Service.ListContactRuns().Runs, r => r.Run == made.Run);
        Assert.Equal((1, "all"), (run.Created, run.Undone));
        ContactUndoOutcome again = Service.UndoContactChanges(undone.Run!);
        Keep(again.Run, again.Entries);
        Same(held.Contact.Values, Assert.Single(Own()).Contact.Values);
        Assert.Equal(days, Held(Hub).Days);
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AChange_TouchesOnlyWhatWasAsked_AndAnOldMarkWritesNothing()
    {
        Look(contacts => Samples.MakeFull(contacts, Hub));
        FullContact before = Assert.Single(Own());
        ContactView read = Read(Row(string.Empty).Id);
        Assert.True(read.NotesHaveFormatting);
        Dictionary<string, object?> asked = new()
        {
            ["JobTitle"] = "Something else",
            ["HomeTelephoneNumber"] = "020 7946 0199",
            ["BusinessAddressCity"] = "Elsewhere",
            ["Children"] = new[] { "Three", "Four, with a comma" },
            ["Sensitivity"] = "private",
            ["NoAging"] = false,
            ["Hobby"] = string.Empty,
        };
        ContactChangesOutcome changed = Change(Entry("change", read, asked));
        ContactChangeView told = changed.Entries[0];

        FullContact after = Assert.Single(Own());
        Assert.DoesNotContain("Hobby", after.Contact.Values.Keys);
        Same(Expected(before.Contact.Values, asked, told), after.Contact.Values);
        Assert.Empty(before.DifferentBesideTheFields(after));

        // The first entry could be done, the second has the mark of before the change.
        OperationOutcomeException refused = Assert.Throws<OperationOutcomeException>(() => Service.ChangeContacts(new[]
        {
            new ContactChangeRequest
            {
                Action = "create",
                FolderId = ContactsFolder(),
                Fields = new Dictionary<string, object?> { ["FullName"] = "Berta Voorbeeld", ["Suffix"] = Tag },
            },
            Entry("change", read, new Dictionary<string, object?> { ["JobTitle"] = "Too late" }),
        }));
        Assert.Equal(MutationOutcome.Unchanged, refused.Outcome);
        Assert.Contains("Entry 2: The contact was changed after this mark.", refused.Message, StringComparison.Ordinal);
        FullContact still = Assert.Single(Own());
        Assert.Equal(after.Contact.MarkUtc, still.Contact.MarkUtc);
        Same(after.Contact.Values, still.Contact.Values);

        _ = Undo(changed);
        AsBefore(before, Assert.Single(Own()));
    }

    /// <summary>Outlook fills in fields beside the one that is set: a name behind an address, an address out of its parts.</summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AnUndo_LeavesNothingOfWhatOutlookFilledIn()
    {
        Look(contacts => contacts.Create(Hub, Values(("FirstName", "Anna"), ("HomeAddressStreet", "1 Made-up Street"))));
        FullContact before = Assert.Single(Own());
        ContactChangesOutcome changed = Change(Entry("change", Read(Row(string.Empty).Id), new Dictionary<string, object?>
        {
            ["LastName"] = "Voorbeeld",
            ["HomeAddressCity"] = "Elsewhere",
            ["OtherAddress"] = "2 Made-up Street\n1234 AB Voorbeeldstad\nNederland",
            ["Email1Address"] = "anna@example.com",
        }));
        Assert.NotEmpty(changed.Entries[0].FilledIn!);

        _ = Undo(changed);
        AsBefore(before, Assert.Single(Own()));
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AnEditInAnOpenWindow_IsNotOverwritten()
    {
        string entryId = Look(contacts => contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), ("JobTitle", "Baker"))));
        string id = Row(string.Empty).Id;
        FullContact before = Assert.Single(Own());

        ContactChangesOutcome WhileOpen(string action, Action<object>? edit) => Look(contacts => contacts.WhileOpen(Hub, entryId, edit, () =>
            Service.ChangeContacts(new[]
            {
                Entry(action, Read(id), action == "change" ? new Dictionary<string, object?> { ["CompanyName"] = "Example" } : null),
            })));

        foreach (string action in new[] { "change", "delete" })
        {
            ContactChangesOutcome refused = WhileOpen(action, item => LiveContacts.SetProperty(item, "JobTitle", "Typed by a person"));
            Assert.Null(refused.Run);
            Assert.Contains("it is open in Outlook with changes that are not saved", Assert.Single(refused.Entries).Error, StringComparison.Ordinal);
            FullContact still = Assert.Single(Own());
            AsBefore(before, still);
            Assert.Equal(before.Contact.MarkUtc, still.Contact.MarkUtc);
        }

        // A window in which nothing was typed is in nobody's way.
        ContactChangesOutcome changed = WhileOpen("change", null);
        Keep(changed.Run, changed.Entries);
        Assert.Equal(("Example", "Baker"), (Own()[0].Contact.Values["CompanyName"], Own()[0].Contact.Values["JobTitle"]));
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AMerge_IsOneCall_AndItsUndoBringsEveryContactBackAsItWas()
    {
        Look(contacts =>
        {
            Samples.MakeFull(contacts, Hub, ("CompanyName", "Eerste BV"));
            Samples.MakeFull(contacts, Hub, ("CompanyName", "Tweede BV"), (ContactFields.Photo, Samples.Picture("second.png", 160)));
            return contacts.Create(Hub, Values(("FullName", "A. Voorbeeld"), ("CompanyName", "Derde BV"), ("Body", "Prefers to be called.")));
        });
        Dictionary<string, FullContact> before = Own().ToDictionary(c => c.Contact.Values["CompanyName"]);
        ContactReadOutcome three = Service.ReadContacts(new[] { Row("eerste").Id, Row("tweede").Id, Row("derde").Id });
        Assert.All(three.Contacts, c => Assert.Null(c.Error));
        ContactView kept = three.Contacts[0];
        Dictionary<string, object?> taken = new()
        {
            ["Email3Address"] = "a.voorbeeld@example.com",
            ["HomeTelephoneNumber"] = "020 7946 0198",
            ["Children"] = new[] { "One", "Two", "Three" },
            ["Body"] = kept.Fields!["Body"] + "\n\n" + three.Contacts[2].Fields!["Body"],
            [ContactFields.Photo] = Samples.Picture("merged.png", 230),
        };
        ContactChangesOutcome merged = Change(
            Entry("change", kept, taken), Entry("delete", three.Contacts[1]), Entry("delete", three.Contacts[2]));

        string deletedItems = Look(contacts => contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder)!);
        Dictionary<string, FullContact> after = Own().ToDictionary(c => c.Contact.Values["CompanyName"]);
        taken.Remove(ContactFields.Photo);
        Same(Expected(before["Eerste BV"].Contact.Values, taken, merged.Entries[0]), after["Eerste BV"].Contact.Values);
        Assert.NotEqual(before["Eerste BV"].Rest[FullContact.Attachments], after["Eerste BV"].Rest[FullContact.Attachments]);
        Assert.Equal(new[] { deletedItems, deletedItems }, new[] { after["Tweede BV"].FolderId, after["Derde BV"].FolderId });
        Assert.Equal(1, Service.ListContacts(Marker).Matched);

        ContactUndoOutcome undone = Undo(merged);
        Assert.Equal(new[] { 3, 2, 1 }, undone.Entries.Select(e => e.Entry));
        after = Own().ToDictionary(c => c.Contact.Values["CompanyName"]);
        Assert.Equal(before.Count, after.Count);
        foreach ((string company, FullContact was) in before)
        {
            AsBefore(was, after[company]);
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void ThePicture_IsPutIn_Saved_Replaced_AndTakenAway()
    {
        Look(contacts => contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld")), beforeSave: Samples.AttachText));
        string folder = LiveOutlookTestMailer.TestFolderNamePrefix + "-" + Marker;
        string id = Row(string.Empty).Id;
        List<byte[]> saved = new();
        try
        {
            foreach (string picture in new[] { Samples.Picture("one.png", 40), Samples.Picture("two.png", 200) })
            {
                ContactChangeView told = Change(Entry("change", Read(id), new Dictionary<string, object?> { [ContactFields.Photo] = picture })).Entries[0];
                Assert.False(told.StoredOtherwise?.ContainsKey(ContactFields.Photo) ?? false, "The answer says that the picture is not there.");
                IReadOnlyList<ContactAttachmentView> attachments = Read(id).Attachments!;
                Assert.Single(attachments, a => a.Photo == null);
                ContactAttachmentView photo = Assert.Single(attachments, a => a.Photo == true);
                byte[] file = File.ReadAllBytes(Service.SaveAttachment(id, photo.Index, folder).SavedPath);
                Assert.Equal(OwnPicture(), file);
                saved.Add(file);
            }

            Assert.NotEqual(saved[0], saved[1]);
            _ = Change(Entry("change", Read(id), new Dictionary<string, object?> { [ContactFields.Photo] = string.Empty }));
            Assert.Null(Assert.Single(Read(id).Attachments!).Photo);
            Assert.Null(OwnPicture());
        }
        finally
        {
            ScratchFiles.TryDeleteTree(Path.Combine(AttachmentFileWriter.DownloadFolder, folder));
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AGroup_IsMade_GetsAndLosesAMember_IsMovedAndDeleted()
    {
        ContactChangeView made = Change(new ContactChangeRequest
        {
            Action = "create",
            FolderId = ContactsFolder(),
            Fields = new Dictionary<string, object?>
            {
                [ContactFields.GroupName] = "Voorbeelden " + Tag,
                [ContactFields.Members] = new[] { "Anna Voorbeeld <anna@example.com>", "berta@example.com" },
                ["Body"] = "Notes of the group",
            },
        }).Entries[0];
        ContactView read = Read(made.Id!);
        Assert.True(read.Group);
        Assert.Equal("Notes of the group", read.Fields!["Body"]);
        Assert.Equal(new[] { "anna@example.com", "berta@example.com" }, OwnMembers());

        // As an assistant does it: the whole list, without the one and with the other.
        string[] members = ((string[])read.Fields![ContactFields.Members]).Where(m => !m.Contains("anna@", StringComparison.Ordinal)).Append("Carla <carla@example.com>").ToArray();
        _ = Change(Entry("change", read, new Dictionary<string, object?> { [ContactFields.Members] = members }));
        Assert.Equal(new[] { "berta@example.com", "carla@example.com" }, OwnMembers());

        string folder = MakeFolder("Groups");
        _ = Change(Entry("move", Read(made.Id!), folder: folder));
        Assert.Equal(folder, Id(Assert.Single(Own()).FolderId));
        Assert.Equal(new[] { "berta@example.com", "carla@example.com" }, OwnMembers());

        _ = Change(Entry("delete", Read(made.Id!)));
        Assert.Equal(0, Service.ListContacts(Marker).Matched);
        Assert.Equal(Look(contacts => contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder)), Assert.Single(Own()).FolderId);
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void ANewFolderUnderContacts_TakesAContact_ThereAndBack()
    {
        Look(contacts => Samples.MakeFull(contacts, Hub));
        FullContact before = Assert.Single(Own());
        string id = Row(string.Empty).Id;
        string contactsFolder = ContactsFolder();
        string folder = MakeFolder("People");
        Assert.True(ListsEmpty(folder), "The list has no line for the new folder.");

        // From a move on the contact goes by the id in its answer: in an Exchange mailbox the old one leads nowhere.
        foreach (string target in new[] { folder, contactsFolder })
        {
            ContactChangeView moved = Change(Entry("move", Read(id), folder: target)).Entries[0];
            id = moved.Id!;
            Assert.Equal(target, moved.FolderId);
            Assert.Equal(target, Read(id).FolderId);
            FullContact there = Assert.Single(Own());
            Assert.Equal(target, Id(there.FolderId));
            Same(before.Contact.Values, there.Contact.Values);
            Assert.Empty(before.DifferentBesideTheFields(there));
        }
    }

    /// <summary>
    /// The contact is in a folder that is not the one Outlook would choose for a contact: what goes astray would go to the
    /// profile's default mailbox.
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AContactAndAGroup_ThatAreGoneForGood_AreMadeAgainFromTheirCopies()
    {
        bool dated = _fixture.Settings.MachineProfile == LiveMachineProfile.Portable;
        string people = Look(contacts =>
        {
            string folder = contacts.MakeFolder(Hub, "People");
            _ = contacts.Move(Hub, Samples.MakeFull(contacts, Hub, dated ? [("Birthday", "1980-04-12"), ("Anniversary", "2005-06-18")] : []), Hub, folder);
            _ = contacts.Create(
                Hub,
                Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "Anna Voorbeeld <anna@example.com>\nberta@example.com"), ("Categories", "One")),
                beforeSave: LiveContactSamples.FormatNotes);
            return folder;
        });
        static bool IsGroup(FullContact contact) => contact.Contact.Values.ContainsKey(ContactFields.GroupName);
        Dictionary<bool, FullContact> before = Own().ToDictionary(IsGroup);
        (int Contacts, int Deleted, int Days) held = Held(Hub);
        int days = Look(contacts => contacts.Appointments().Count);
        Assert.Equal(dated ? 2 : 0, days);
        ContactChangesOutcome deleted = Change(Entry("delete", Read(Row("maria").Id)), Entry("delete", Read(Row("voorbeelden").Id)));

        // Outlook made nothing else of them.
        Assert.Equal((held.Contacts - 1, held.Deleted + 2, held.Days), Held(Hub));

        // Deleted Items is emptied. The days in the calendar stay, as they do for a person.
        foreach (FullContact gone in Own())
        {
            _ = LiveOutlookTestMailer.DeleteItemByEntryId(Hub, gone.Contact.EntryId, Marker);
        }

        Assert.Empty(Own());
        Assert.All(Undo(deleted).Entries, back => Assert.True(back.MadeAgain));
        Dictionary<bool, FullContact> after = Own().ToDictionary(IsGroup);
        Assert.Equal(before.Count, after.Count);
        AsBefore(before[false], after[false]);
        AsBefore(before[true], after[true]);
        Assert.Equal(people, after[false].FolderId);

        // Each is there once, and so is each of its days.
        Assert.Equal(held, Held(Hub));
        Assert.Equal(1, Look(contacts => contacts.Holds(Hub, people)));
        Assert.Equal(days, Look(contacts => contacts.Appointments().Count));
    }

    /// <summary>
    /// A search is refused while a folder of mail holds something the index does not have, and Deleted Items is one: it has to
    /// hold nothing the index leaves out once a contact and a group are deleted into it.
    /// </summary>
    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "SearchIndex")]
    public void ADeletedContactAndADeletedGroup_KeepNoSearchFromAnswering()
    {
        SearchCheckScope deletedItems = Look(contacts => new SearchCheckScope
        {
            StoreEntryId = contacts.StoreId(Hub),
            FolderEntryId = contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder),
            IncludeSubfolders = false,
        });
        SearchRequest question = new() { Query = Marker, StoreId = LiveIds.StoreId(Service, Hub) };
        MailboxCheckView Counted(string when)
        {
            // The test account on the Exchange machine keeps part of its mail there, for which every search of it is refused.
            if (_fixture.Settings.MachineProfile == LiveMachineProfile.Portable)
            {
                _ = Service.SearchWhenReady(question, _output.WriteLine);
            }

            // A search answers at once, because it reads from Outlook what has just come in. Later ones go by the index, which has to take it in too.
            LiveWaitBudget budget = LiveWaitBudget.OfSeconds(LiveInboxArrival.DeadlineSeconds);
            MailboxCheckView counted;
            while ((counted = Assert.Single(Service.CheckSearch(deletedItems).Mailboxes!)).InOutlook != counted.InIndex && budget.HasTimeLeft)
            {
                Thread.Sleep(TimeSpan.FromSeconds(1));
            }

            _output.WriteLine($"{when}: Deleted Items holds {counted.InOutlook} in Outlook and {counted.InIndex} in the index, {counted.Verdict}, after {budget.Elapsed.TotalSeconds:F0} s");
            Assert.Equal(counted.InOutlook, counted.InIndex);
            return counted;
        }

        long before = Counted("before").InOutlook!.Value;
        foreach (Dictionary<string, string> values in new[]
        {
            Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com")),
            Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "anna@example.com")),
        })
        {
            _ = Look(contacts => contacts.Create(Hub, values));
            _ = Change(Entry("delete", Read(Row(string.Empty).Id)));
            Assert.Equal(++before, Counted("a " + (values.ContainsKey(ContactFields.GroupName) ? "group" : "contact") + " deleted").InOutlook);
        }
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public async Task OverTheWire_AContactIsMade_Read_Changed_Deleted_AndPutBack()
    {
        string contactsFolder = ContactsFolder();
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(6));

        async Task<JsonElement> Call(string tool, object arguments)
        {
            JsonElement answer = await client.CallToolAsync(tool, arguments);
            Assert.False(answer.TryGetProperty("error", out JsonElement error), tool + " failed: " + error);
            return answer;
        }

        // On the Exchange machine the client lets a contact be written only after it read it whole, so each write is followed by a read.
        async Task<JsonElement> ReadOne(string id) => (await Call("read_contacts", new { ids = new[] { id } })).GetProperty("contacts")[0];

        async Task<(string Run, JsonElement Entry)> ChangeOne(object change)
        {
            JsonElement answer = await Call("change_contacts", new { changes = new[] { change } });
            Assert.True(answer.TryGetProperty("run", out JsonElement written), "Not done: " + answer.GetProperty("entries")[0]);
            string run = KeepWired(written.GetString()!);
            Assert.True(answer.GetProperty("done").GetInt32() == 1, "Not done: " + answer.GetProperty("entries")[0]);
            return (run, answer.GetProperty("entries")[0]);
        }

        JsonElement listed = await Call("list_contacts", new { filter = Marker, store_id = WireIds.StoreId(Hub) });
        Assert.True(listed.GetProperty("folders").EnumerateArray().Any(f => f.GetProperty("folderId").GetString() == contactsFolder), "The list has no line for the hub's Contacts.");
        Assert.Equal(0, listed.GetProperty("matched").GetInt32());

        (_, JsonElement made) = await ChangeOne(new
        {
            action = "create",
            folder_id = contactsFolder,
            fields = new Dictionary<string, object>
            {
                ["FullName"] = "Zoë Voorbeeld",
                ["Suffix"] = Tag,
                ["MobileTelephoneNumber"] = "+1 206 555 0123",
                ["Children"] = new[] { "One", "Two" },
                ["Categories"] = new[] { "One, with a comma" },
                ["Journal"] = true,
            },
        });
        string id = made.GetProperty("id").GetString()!;
        JsonElement read = await ReadOne(id);
        Assert.Equal(new[] { "One", "Two" }, read.GetProperty("fields").GetProperty("Children").EnumerateArray().Select(c => c.GetString()));
        Assert.Equal("One, with a comma", Assert.Single(read.GetProperty("fields").GetProperty("Categories").EnumerateArray()).GetString());
        Assert.True(read.GetProperty("fields").GetProperty("Journal").GetBoolean());

        (_, JsonElement changed) = await ChangeOne(new
        {
            action = "change",
            id,
            mark = read.GetProperty("mark").GetString(),
            fields = new Dictionary<string, object> { ["JobTitle"] = "Tester", ["Journal"] = false },
        });
        read = await ReadOne(id);
        Assert.Equal(changed.GetProperty("mark").GetString(), read.GetProperty("mark").GetString());
        Assert.Equal("Tester", read.GetProperty("fields").GetProperty("JobTitle").GetString());
        Assert.False(read.GetProperty("fields").TryGetProperty("Journal", out _), "A no is an empty field, and an empty field is left out.");
        FullContact before = Assert.Single(Own());
        string number = Marker + " 555-0123";
        listed = await Call("list_contacts", new { filter = number });
        Assert.Equal(1, listed.GetProperty("matched").GetInt32());

        (string deleted, _) = await ChangeOne(new { action = "delete", id, mark = read.GetProperty("mark").GetString() });
        listed = await Call("list_contacts", new { filter = number });
        Assert.Equal(0, listed.GetProperty("matched").GetInt32());

        JsonElement undone = await Call("undo_contact_changes", new { run = deleted });
        string undoing = KeepWired(undone.GetProperty("run").GetString()!);
        Assert.Equal(1, undone.GetProperty("done").GetInt32());
        JsonElement runs = (await Call("undo_contact_changes", new { })).GetProperty("runs");
        Assert.True(
            runs.EnumerateArray().Any(r => r.GetProperty("run").GetString() == undoing && r.GetProperty("undoes").GetString() == deleted),
            "The undo is not among the runs that can be undone.");
        AsBefore(before, Assert.Single(Own()));
        Assert.Equal(contactsFolder, (await ReadOne(id)).GetProperty("folderId").GetString());

        Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "The server must end when its input ends.");
    }

    // ------------------------------------------------------------------ through the product

    /// <summary>One call of change_contacts of which every entry has to be done.</summary>
    private ContactChangesOutcome Change(params ContactChangeRequest[] changes)
    {
        ContactChangesOutcome answer = Service.ChangeContacts(changes);
        Keep(answer.Run, answer.Entries);
        Assert.Equal(changes.Length, answer.Done);
        return answer;
    }

    /// <summary>The undo of a call, of which every entry has to be undone.</summary>
    private ContactUndoOutcome Undo(ContactChangesOutcome changes)
    {
        ContactUndoOutcome answer = Service.UndoContactChanges(changes.Run!);
        Keep(answer.Run, answer.Entries);
        Assert.Equal(changes.Done, answer.Done);
        return answer;
    }

    private static ContactChangeRequest Entry(string action, ContactView contact, Dictionary<string, object?>? fields = null, string? folder = null)
    {
        return new ContactChangeRequest { Action = action, Id = contact.Id, Mark = contact.Mark, Fields = fields, FolderId = folder };
    }

    private ContactView Read(string id)
    {
        ContactView read = Service.ReadContacts(new[] { id }).Contacts[0];
        Assert.Null(read.Error);
        Assert.Null(read.NotRead);
        return read;
    }

    /// <summary>Whether list_contacts names this folder, with none of this run's contacts in it.</summary>
    private bool ListsEmpty(string folderId) => Service.ListContacts(Marker).Folders.Any(f => f.FolderId == folderId && f.Matched == 0);

    /// <summary>The one contact of this run that also fits these words.</summary>
    private ContactRowView Row(string words)
    {
        ContactListOutcome list = Service.ListContacts(Marker + " " + words);
        Assert.Equal(1, list.Matched);
        return Assert.Single(list.Folders.SelectMany(f => f.Contacts));
    }

    /// <summary>A folder below the hub's Contacts, made by create_folder under a name the cleanup knows. It has to be a contacts folder.</summary>
    private string MakeFolder(string label)
    {
        string name = LiveOutlookTestMailer.TestFolderNamePrefix + " " + Marker + " " + label;
        string id = LiveIds.CreateTestFolder(Service, Hub, ContactsFolder(), name).FolderId;
        Assert.Equal(2, Look(contacts =>
        {
            using ComScope com = new();
            dynamic parent = com.Keep(contacts.Folder(Hub, contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!));
            return (int)com.Keep(com.Keep(parent.Folders)[name]).DefaultItemType;
        }));
        return id;
    }

    /// <summary>
    /// Notes a run made in this process, whose copies are removed when the test ends, and asks that every entry of it is done. Only
    /// one that made a contact again may say something with it: where the one from before can still be.
    /// </summary>
    private void Keep(string? run, IReadOnlyList<ContactChangeView> entries)
    {
        if (run != null)
        {
            Keep(ContactCopyFolder.OfRun(run), run);
        }

        Assert.All(entries, e => Assert.True(e.Done && (e.Error == null || e.MadeAgain == true), "Entry " + e.Entry + ": " + e.Error));
        Assert.NotNull(run);
    }

    /// <summary>The same for a run of the server process, which copies to the folder of the person whose Outlook this is.</summary>
    private string KeepWired(string run)
    {
        Assert.True(ContactCopyFolder.IsPlainName(run));
        string folder = Path.Combine(AuditLog.DefaultDirectory, "contacts", run);
        Assert.True(Directory.Exists(folder), "The server did not copy the contact before it wrote.");
        Keep(folder, run);
        return run;
    }

    /// <summary>Notes the folder of a run, and in the ledger each entry id the run left a contact under.</summary>
    private void Keep(string folder, string run)
    {
        _copies.Add(folder);
        foreach (ContactRunEntry entry in ContactJournal.Read(run, DateTime.UtcNow, File.ReadLines(Path.Combine(folder, "journal.jsonl"))).Entries)
        {
            LiveArtifactLedger.Record(entry.After?.Store ?? Hub, entry.After?.EntryId ?? entry.WrittenEntryId, Marker, "contact run");
        }
    }

    // ------------------------------------------------------------------ past the product

    /// <summary>How many items a mailbox's Contacts, Deleted Items and Calendar hold in all.</summary>
    private (int Contacts, int Deleted, int Days) Held(string store) => Look(contacts =>
    {
        int Holds(int folder) => contacts.Holds(store, contacts.DefaultFolderId(store, folder)!);
        return (Holds(LiveContacts.ContactsFolder), Holds(LiveContacts.DeletedItemsFolder), Holds(LiveContacts.CalendarFolder));
    });

    /// <summary>The same for every mailbox a test may write contacts in.</summary>
    private Dictionary<string, (int Contacts, int Deleted, int Days)> HeldAnywhere() => Look(contacts => contacts.WritableStores()).ToDictionary(s => s, Held);

    private T Look<T>(Func<LiveContacts, T> look) => LiveContacts.Run(_fixture.Settings, Marker, look);

    /// <summary>Every contact of this run, in Deleted Items too, as the helper finds and reads them.</summary>
    private IReadOnlyList<FullContact> Own() => Look(contacts => contacts.Contacts().Select(i => Samples.ReadFull(contacts, i.Store, i.EntryId)).ToList());

    private byte[]? OwnPicture() => Look(contacts =>
    {
        TestContactItem own = contacts.Contacts().Single();
        return contacts.With(own.Store, own.EntryId, Samples.PictureOf);
    });

    /// <summary>The addresses of the members of the one group of this run.</summary>
    private IEnumerable<string> OwnMembers() => Assert.Single(Own()).Contact.Values[ContactFields.Members]
        .Split(ContactFields.ListSeparator)
        .Select(m => m[(m.LastIndexOf('<') + 1)..].TrimEnd('>'))
        .Order(StringComparer.Ordinal);

    /// <summary>A mailbox's own Contacts, as the tools name it: the hub's when none is named.</summary>
    private string ContactsFolder(string? store = null) => Id(Look(contacts => contacts.DefaultFolderId(store ?? Hub, LiveContacts.ContactsFolder)!));

    private static string Id(string folderEntryId) => OutlookIds.FolderIdFromEntryId(folderEntryId)!;

    // ------------------------------------------------------------------ the comparison

    /// <summary>What has to stand in a contact: what stood there, what was asked, and what the answer says Outlook made of it.</summary>
    private static Dictionary<string, object?> Expected(IReadOnlyDictionary<string, string> before, IReadOnlyDictionary<string, object?> asked, ContactChangeView told)
    {
        Dictionary<string, object?> values = before.ToDictionary(v => v.Key, v => (object?)v.Value);
        foreach ((string name, object? value) in asked
            .Concat(told.FilledIn?.Select(f => new KeyValuePair<string, object?>(f.Key, f.Value)) ?? [])
            .Concat(told.StoredOtherwise?.Select(f => new KeyValuePair<string, object?>(f.Key, f.Value.Stored)) ?? []))
        {
            values[name] = value;
        }

        return values;
    }

    /// <summary>Two readings of a contact hold the same in every field.</summary>
    private static void Same<TOne, TOther>(IEnumerable<KeyValuePair<string, TOne>> one, IEnumerable<KeyValuePair<string, TOther>> other)
    {
        Assert.Empty(LiveContactRules.Differences(Plain(one), Plain(other)));
    }

    /// <summary>
    /// The filled fields as plain texts: the tools give a list as texts and a line's end as Outlook does not, and Outlook itself
    /// gives a list as one text, in an order of its own.
    /// </summary>
    private static Dictionary<string, string> Plain<T>(IEnumerable<KeyValuePair<string, T>> fields)
    {
        Dictionary<string, string> plain = new(StringComparer.Ordinal);
        foreach ((string name, T value) in fields)
        {
            string text = value switch
            {
                IEnumerable<string> list => string.Join(ContactFields.ListSeparator, list),
                bool yes => yes ? "true" : string.Empty,
                _ => (string)(object)value!,
            };
            text = ContactFields.Find(name)?.Kind == ContactFieldKind.List
                ? string.Join(ContactFields.ListSeparator, text.Split(',', ';', ContactFields.ListSeparator).Select(t => t.Trim()).Where(t => t.Length > 0).Order(StringComparer.Ordinal))
                : text.Replace("\r\n", "\n", StringComparison.Ordinal).TrimEnd();
            if (text.Length > 0)
            {
                plain[name] = text;
            }
        }

        return plain;
    }

    /// <summary>
    /// A contact is as it was: every field, its folder, its picture, the file beside it, its own property, and the bold and
    /// italic of its notes. Whether Outlook gives the notes letter for letter as before is written down and not asked for.
    /// </summary>
    private void AsBefore(FullContact before, FullContact after)
    {
        Same(before.Contact.Values, after.Contact.Values);
        Assert.Equal(before.FolderId, after.FolderId);
        IReadOnlyList<string> different = before.DifferentBesideTheFields(after);
        _output.WriteLine("different beside the fields: " + (different.Count == 0 ? "nothing" : string.Join("; ", different)));
        Assert.DoesNotContain(different, d => !d.StartsWith(FullContact.NotesHash, StringComparison.Ordinal));
    }
}
