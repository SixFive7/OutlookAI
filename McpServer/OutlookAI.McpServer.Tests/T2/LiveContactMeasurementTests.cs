using System.Diagnostics;
using System.Globalization;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Contacts;
using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T2.LiveContactSamples;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What Outlook does with contacts by itself, measured before the contact tools are written against it: one test for each
/// question, in the order that matters most. A test writes what it saw as one line of JSON for each step
/// (<see cref="LiveContactFixture.LinePrefix"/>) and holds Outlook to no answer. It fails when a step could not be answered or
/// when something stays behind; the steps after a failed one still run.
/// <para>
/// Every name, address and number in it is made up. The numbers of question B come with the question; the others are from the
/// ranges kept for film and television.
/// </para>
/// </summary>
[Collection(LiveCollections.Contacts)]
[Trait("Category", "Live")]
[TestCaseOrderer(ByMethodName.TypeName, ByMethodName.AssemblyName)]
public sealed class LiveContactMeasurementTests
{
    private const string MobileByTag = LiveContacts.TagProperties + "3A1C001F";
    private const string CategoriesByName = "urn:schemas-microsoft-com:office:office#Keywords";
    private const string ChildrenByTag = LiveContacts.TagProperties + "3A58101F";
    private const string CompaniesByTag = LiveContacts.CommonProperties + "8539101F";
    private const string HasPictureByTag = LiveContacts.AddressProperties + "8015000B";

    private static readonly string[] Numbers =
    {
        "+31612345678", "+31 6 12345678", "0612345678", "+31 (0)6 12345678", "+4915112345678", "+1 206 555 0123",
    };

    /// <summary>The MAPI addresses of the fields a list shows, and of the ones a table is likely to refuse by name.</summary>
    private static readonly Dictionary<string, string> TableAddresses = new(StringComparer.Ordinal)
    {
        ["DLName"] = LiveContacts.AddressProperties + "8053001F",
        ["FullName"] = LiveContacts.TagProperties + "3001001F",
        ["CompanyName"] = LiveContacts.TagProperties + "3A16001F",
        ["JobTitle"] = LiveContacts.TagProperties + "3A17001F",
        ["FileAs"] = LiveContacts.AddressProperties + "8005001F",
        ["Email1Address"] = LiveContacts.AddressProperties + "8083001F",
        ["Email2Address"] = LiveContacts.AddressProperties + "8093001F",
        ["Email3Address"] = LiveContacts.AddressProperties + "80A3001F",
        ["Email1DisplayName"] = LiveContacts.AddressProperties + "8080001F",
        ["MobileTelephoneNumber"] = MobileByTag,
        ["BusinessTelephoneNumber"] = LiveContacts.TagProperties + "3A08001F",
        ["Business2TelephoneNumber"] = LiveContacts.TagProperties + "3A1B001F",
        ["HomeTelephoneNumber"] = LiveContacts.TagProperties + "3A09001F",
        ["Home2TelephoneNumber"] = LiveContacts.TagProperties + "3A2F001F",
        ["OtherTelephoneNumber"] = LiveContacts.TagProperties + "3A1F001F",
        ["PrimaryTelephoneNumber"] = LiveContacts.TagProperties + "3A1A001F",
        ["CompanyMainTelephoneNumber"] = LiveContacts.TagProperties + "3A57001F",
        ["AssistantTelephoneNumber"] = LiveContacts.TagProperties + "3A2E001F",
        ["CallbackTelephoneNumber"] = LiveContacts.TagProperties + "3A02001F",
        ["CarTelephoneNumber"] = LiveContacts.TagProperties + "3A1E001F",
        ["RadioTelephoneNumber"] = LiveContacts.TagProperties + "3A1D001F",
        ["PagerNumber"] = LiveContacts.TagProperties + "3A21001F",
        ["ISDNNumber"] = LiveContacts.TagProperties + "3A2D001F",
        ["TelexNumber"] = LiveContacts.TagProperties + "3A2C001F",
        ["TTYTDDTelephoneNumber"] = LiveContacts.TagProperties + "3A4B001F",
        ["BusinessFaxNumber"] = LiveContacts.TagProperties + "3A24001F",
        ["HomeFaxNumber"] = LiveContacts.TagProperties + "3A25001F",
        ["OtherFaxNumber"] = LiveContacts.TagProperties + "3A23001F",
        ["Children"] = ChildrenByTag,
        ["Companies"] = CompaniesByTag,
        ["Categories"] = CategoriesByName,
        ["Body"] = LiveContacts.TagProperties + "1000001F",
    };

    private readonly LiveContactFixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _failed = new();
    private string _question = string.Empty;

    public LiveContactMeasurementTests(LiveContactFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private LiveContactSamples Samples => _fixture.Samples;

    // ------------------------------------------------------------------ A

    [Fact]
    [Trait("Requires", "PstStore")]
    public void A_BirthdaysAndAnniversaries() => Measure("A birthday", 25, contacts =>
    {
        IReadOnlyList<string> writable = contacts.WritableStores();
        Step("the stores", seen =>
        {
            seen["measured"] = writable.Select(contacts.Describe).ToArray();
            seen["not measured, because no test may write there"] = contacts.StoreNames().Except(writable).Select(contacts.Describe).ToArray();
        });
        foreach (string store in writable)
        {
            Birthdays(contacts, store);
        }
    });

    private void Birthdays(LiveContacts contacts, string store)
    {
        string place = contacts.Describe(store);
        TestContactCensus before = contacts.Appointments();
        string contactsFolder = contacts.DefaultFolderId(store, LiveContacts.ContactsFolder)!;
        string id = string.Empty;

        // One step: the action, then the appointments there are, and the tag on any that lacks it before the contact's link moves on.
        void Act(string step, Func<Dictionary<string, object?>, string> action)
        {
            Step(place + ": " + step, seen =>
            {
                id = action(seen);
                TestContactCensus now = contacts.Appointments();
                seen["appointments"] = now.Items.Select(i => contacts.Describe(i.Store) + " " + i.Folder + ": " + i.Subject).ToArray();
                seen["items more than at the start"] = Growth(before, now);
                if (contacts.Opens(store, id))
                {
                    _ = contacts.With(store, id, item =>
                    {
                        seen["birthday link"] = Link(contacts, item, LiveContacts.BirthdayLink);
                        seen["anniversary link"] = Link(contacts, item, LiveContacts.AnniversaryLink);
                        seen["appointments that lacked the tag"] =
                            new[] { LiveContacts.BirthdayLink, LiveContacts.AnniversaryLink }.Count(l => contacts.TagLinkedAppointment(item, l));
                        return true;
                    });
                }
            });
        }

        string Phone(string number) => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "MobileTelephoneNumber", number));

        Act("first save", seen =>
        {
            string made = contacts.Create(
                store,
                Values(("FullName", "Anna Voorbeeld"), ("MobileTelephoneNumber", "+1 206 555 0123"), ("Birthday", "1980-04-12"), ("Anniversary", "2005-06-18")),
                afterSave: i => seen["links on the item right after its save"] =
                    new[] { LiveContacts.LinkId(i, LiveContacts.BirthdayLink) != null, LiveContacts.LinkId(i, LiveContacts.AnniversaryLink) != null });
            seen["the birthday as an appointment"] = contacts.With(store, made, i => contacts.LinkedAppointment(i, LiveContacts.BirthdayLink)) is TestContactItem birthday
                ? contacts.With(birthday.Store, birthday.EntryId, Fields("Start", "End", "AllDayEvent", "IsRecurring", "ReminderSet", "BusyStatus", "Sensitivity", "Categories"))
                : null;
            return made;
        });
        Act("saved again, nothing touched", _ => contacts.Change(store, id, _ => { }));
        Act("saved again, the number set to what it was", _ => Phone("+1 206 555 0123"));
        Act("another number", _ => Phone("+1 206 555 0124"));
        Act("another name", _ => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "FullName", "Berta Voorbeeld")));
        Act("another birthday", _ => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "Birthday", new DateTime(1981, 5, 13))));
        if (LiveStoreWriteGuard.Allowlist.IsAllowed(store, StoreWriteKind.Folder))
        {
            Act("moved to another contacts folder", _ => contacts.Move(store, id, store, contacts.MakeFolder(store, "Birthdays")));
            Act("another number there", _ => Phone("+1 206 555 0125"));
        }

        Act("moved to Deleted Items", _ => contacts.MoveToDeletedItems(store, id));
        Act("moved back to Contacts", _ => contacts.Move(store, id, store, contactsFolder));
        Act("another number after that", _ => Phone("+1 206 555 0126"));
        Act("Outlook's own copy of it", _ => contacts.Copy(store, id));
        string file = NewFile("birthday.msg");
        Act("written to a file", _ =>
        {
            contacts.SaveToFile(store, id, file);
            return id;
        });
        Act("deleted", _ =>
        {
            LiveOutlookTestMailer.DeleteItemByEntryId(store, id, contacts.Marker);
            return id;
        });
        Act("put back from the file", _ => contacts.PutBackFromFile(file, store, contactsFolder));
        Act("another number after that", _ => Phone("+1 206 555 0127"));
        Cleared(contacts, place, before);

        Act("made without a birthday", _ => contacts.Create(store, Values(("FullName", "Carla Voorbeeld"))));
        Act("the birthday added", _ => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "Birthday", new DateTime(1982, 6, 14))));
        Act("the birthday emptied", _ => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "Birthday", LiveContactRules.NoDate)));
        Act("the birthday set anew", _ => contacts.Change(store, id, i => LiveContacts.SetProperty(i, "Birthday", new DateTime(1982, 6, 14))));
        Step(place + ": the appointment deleted, then the contact saved", seen =>
        {
            foreach (TestContactItem appointment in contacts.Appointments().Items)
            {
                _ = LiveOutlookTestMailer.DeleteItemByEntryId(appointment.Store, appointment.EntryId, contacts.Marker);
            }

            id = Phone("+1 206 555 0128");
            seen["appointments"] = contacts.Appointments().Items.Select(i => contacts.Describe(i.Store) + " " + i.Folder).ToArray();
        });
        Cleared(contacts, place, before);
    }

    private void Cleared(LiveContacts contacts, string place, TestContactCensus before)
    {
        Step(place + ": everything removed", seen =>
        {
            int left = LiveContacts.RemoveAll(_fixture.Settings, contacts.Marker);
            IReadOnlyDictionary<string, int> growth = Growth(before, contacts.Appointments());
            seen["left"] = left;
            seen["items more than at the start"] = growth;
            Assert.True(left == 0 && growth.Values.All(v => v <= 0), "Something of the birthdays is still in a calendar or in Deleted Items.");
        });
    }

    private static Dictionary<string, int> Growth(TestContactCensus before, TestContactCensus now)
    {
        return now.Totals.Where(t => t.Value != before.Totals.GetValueOrDefault(t.Key))
            .ToDictionary(t => t.Key, t => t.Value - before.Totals.GetValueOrDefault(t.Key));
    }

    private static string Link(LiveContacts contacts, object contact, string link)
    {
        if (LiveContacts.LinkId(contact, link) == null)
        {
            return "none";
        }

        return contacts.LinkedAppointment(contact, link) is TestContactItem found
            ? "opens " + contacts.Describe(found.Store) + " " + found.Folder
            : "opens nothing";
    }

    // ------------------------------------------------------------------ B

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void B_WhatIsStoredOtherwiseThanSet() => Measure("B stored otherwise", 25, contacts =>
    {
        foreach (string number in Numbers)
        {
            Stages(
                contacts,
                "number " + number,
                Values(("FullName", "Anna Voorbeeld"), ("MobileTelephoneNumber", number), ("BusinessTelephoneNumber", number), ("BusinessFaxNumber", number)),
                i => new Dictionary<string, object?>
                {
                    ["by name"] = Fields("MobileTelephoneNumber", "BusinessTelephoneNumber", "BusinessFaxNumber")(i),
                    ["mobile by its MAPI property"] = LiveContacts.MapiProperty(i, MobileByTag),
                },
                ("another field was saved", i => LiveContacts.SetProperty(i, "JobTitle", "Tester")),
                ("the MAPI property was written", i => LiveContacts.SetMapiProperty(i, MobileByTag, number)),
                ("another field was saved again", i => LiveContacts.SetProperty(i, "JobTitle", "Tester 2")));
        }

        Emails(contacts);
        Addresses(contacts);
        Names(contacts);
        Lists(contacts);
        EveryField(contacts);
    });

    private void Emails(LiveContacts contacts)
    {
        (string, Action<object>) nameChanged = ("the full name changed", i => LiveContacts.SetProperty(i, "FullName", "Berta Voorbeeld"));
        (string, Action<object>) addressChanged = ("the address changed", i => LiveContacts.SetProperty(i, "Email1Address", "berta@example.com"));
        (string, Action<object>) addressEmptied = ("the address emptied", i => LiveContacts.SetProperty(i, "Email1Address", string.Empty));
        Stages(contacts, "e-mail address alone", Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com")), Email, nameChanged, addressChanged, addressEmptied);
        Stages(
            contacts,
            "e-mail address, then its display name",
            Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com"), ("Email1DisplayName", "Anna at work")),
            Email,
            nameChanged,
            addressChanged,
            addressEmptied);
        Step("display name set before the address", seen => seen["seen"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld")), i =>
        {
            LiveContacts.SetProperty(i, "Email1DisplayName", "Anna at work");
            LiveContacts.SetProperty(i, "Email1Address", "anna@example.com");
            return Email(i);
        }));
        Step("an address in the form name <address>", seen => seen["seen"] =
            contacts.Unsaved(Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "Anna at work <anna@example.com>")), Email));
        Step("a text that is no address", seen => seen["seen"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "no address")), Email));
    }

    private static object Email(object item)
    {
        return new Dictionary<string, object?>
        {
            ["by name"] = Fields("Email1Address", "Email1DisplayName", "Email1AddressType")(item),
            ["display name 8080"] = LiveContacts.MapiProperty(item, LiveContacts.AddressProperties + "8080001F"),
            ["type 8082"] = LiveContacts.MapiProperty(item, LiveContacts.AddressProperties + "8082001F"),
            ["address 8083"] = LiveContacts.MapiProperty(item, LiveContacts.AddressProperties + "8083001F"),
            ["original display name 8084"] = LiveContacts.MapiProperty(item, LiveContacts.AddressProperties + "8084001F"),
            ["entry id 8085"] = LiveContacts.MapiProperty(item, LiveContacts.AddressProperties + "80850102") != null,
        };
    }

    private void Addresses(LiveContacts contacts)
    {
        Func<object, object?> look = Fields(
            "BusinessAddress", "BusinessAddressStreet", "BusinessAddressPostalCode", "BusinessAddressCity", "BusinessAddressState",
            "BusinessAddressCountry", "BusinessAddressPostOfficeBox", "SelectedMailingAddress", "MailingAddress");
        (string, Action<object>) cityChanged = ("the city changed", i => LiveContacts.SetProperty(i, "BusinessAddressCity", "Elsewhere"));
        (string, Action<object>) blockEmptied = ("the block emptied", i => LiveContacts.SetProperty(i, "BusinessAddress", string.Empty));
        foreach ((string country, string block) in new[]
        {
            ("Dutch", "Dorpsstraat 1\r\n1234 AB Voorbeeldstad\r\nNederland"),
            ("British", "1 Made-up Street\r\nLondon\r\nW1A 1AA\r\nUnited Kingdom"),
            ("American", "1 Main Street\r\nSpringfield, IL 62701\r\nUnited States of America"),
            ("one-line", "1 Made-up Street"),
        })
        {
            Stages(contacts, country + " address as one block", Values(("FullName", "Anna Voorbeeld"), ("BusinessAddress", block)), look, cityChanged, blockEmptied);
        }

        (string, string)[] parts =
        {
            ("FullName", "Anna Voorbeeld"), ("BusinessAddressStreet", "Dorpsstraat 1"), ("BusinessAddressPostalCode", "1234 AB"),
            ("BusinessAddressCity", "Voorbeeldstad"), ("BusinessAddressState", "ZH"), ("BusinessAddressCountry", "Nederland"),
        };
        Stages(contacts, "address by its parts", Values(parts), look, cityChanged, blockEmptied);
        Stages(
            contacts,
            "address as a block and by its parts, which differ",
            Values(parts.Append(("BusinessAddress", "Otherstreet 2\r\n5678 CD Elsewhere\r\nNederland")).ToArray()),
            look);
        Stages(
            contacts,
            "home address with the home address as the mailing address",
            Values(("FullName", "Anna Voorbeeld"), ("HomeAddressStreet", "Dorpsstraat 1"), ("BusinessAddressCity", "Elsewhere"), ("SelectedMailingAddress", "home")),
            Fields("HomeAddress", "BusinessAddress", "SelectedMailingAddress", "MailingAddress", "MailingAddressCity"));
    }

    private void Names(LiveContacts contacts)
    {
        Func<object, object?> look = Fields("FullName", "Title", "FirstName", "MiddleName", "LastName", "Suffix", "Initials", "FileAs", "CompanyName", "Subject");
        foreach (string name in new[]
        {
            "Anna Voorbeeld", "Dr. Anna Maria van Voorbeeld Jr.", "Voorbeeld, Anna", "Voorbeeld", "Anna de Vries-Voorbeeld", "Mr. and Mrs. Voorbeeld",
        })
        {
            Step("the parts of '" + name + "'", seen => seen["seen"] = contacts.Unsaved(Values(("FullName", name)), look));
        }

        Step("the whole from parts", seen => seen["seen"] = contacts.Unsaved(
            Values(("Title", "Dr."), ("FirstName", "Anna"), ("MiddleName", "Maria"), ("LastName", "van Voorbeeld"), ("Suffix", "Jr.")), look));
        Step("a whole and a first name that differ", seen => seen["seen"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld"), ("FirstName", "Berta")), look));
        Step("a subject set by hand", seen => seen["seen"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld")), i =>
        {
            LiveContacts.SetProperty(i, "Subject", "Something else");
            return look(i);
        }));

        Stages(
            contacts,
            "name, and what is filed as",
            Values(("FullName", "Anna Voorbeeld")),
            look,
            ("a company was added", i => LiveContacts.SetProperty(i, "CompanyName", "Voorbeeld BV")),
            ("the full name changed", i => LiveContacts.SetProperty(i, "FullName", "Berta Voorbeeld")),
            ("filed as was set by hand", i => LiveContacts.SetProperty(i, "FileAs", "By hand")),
            ("the full name changed after that", i => LiveContacts.SetProperty(i, "FullName", "Carla Voorbeeld")),
            ("filed as was emptied", i => LiveContacts.SetProperty(i, "FileAs", string.Empty)),
            ("the last name changed", i => LiveContacts.SetProperty(i, "LastName", "Andersom")));
        Stages(contacts, "a company alone", Values(("CompanyName", "Voorbeeld BV")), look);
        Stages(contacts, "a number alone", Values(("MobileTelephoneNumber", "+1 206 555 0123")), look);
        Step("how many subjects lacked the tag", seen => seen["count"] = contacts.SubjectsSet);
    }

    private void Lists(LiveContacts contacts)
    {
        foreach ((string field, string address) in new[] { ("Categories", CategoriesByName), ("Children", ChildrenByTag), ("Companies", CompaniesByTag) })
        {
            object Look(object item) => new Dictionary<string, object?>
            {
                ["text"] = Refusable(() => LiveContacts.GetProperty(item, field)),
                ["values"] = LiveContacts.MapiProperty(item, address),
            };

            foreach (string text in new[] { "One, Two", "One; Two", "One,Two;Three", "One\nTwo" })
            {
                Stages(
                    contacts,
                    field + " set as the text '" + text.Replace("\n", "(line break)", StringComparison.Ordinal) + "'",
                    Values(("FullName", "Anna Voorbeeld")).Concat(Values((field, text))).ToDictionary(v => v.Key, v => v.Value),
                    Look);
            }

            Stages(
                contacts,
                field + " set as values with a comma and a semicolon in them",
                Values(("FullName", "Anna Voorbeeld")),
                Look,
                ("the values were set", i => LiveContacts.SetMapiProperty(i, address, new[] { "One, with a comma", "Two; with a semicolon", "Three" })),
                ("another field was saved", i => LiveContacts.SetProperty(i, "JobTitle", "Tester")),
                ("its own text was set again", i => LiveContacts.SetProperty(i, field, LiveContacts.GetProperty(i, field))));
        }
    }

    private void EveryField(LiveContacts contacts)
    {
        Step("every field set, saved, opened again", seen =>
        {
            Dictionary<string, string> set = Filled();
            string id = contacts.Create(Hub, set);
            TestContactReading read = contacts.Read(Hub, id);
            seen["set"] = set.Count;
            seen["different"] = LiveContactRules.Differences(set, read.Values);
            seen["unread"] = read.Unread;

            _ = contacts.Change(Hub, id, i => contacts.Set(i, set.ToDictionary(v => v.Key, _ => string.Empty)));
            TestContactReading emptied = contacts.Read(Hub, id);
            seen["left after every field was emptied"] = emptied.Values;
        });
    }

    // ------------------------------------------------------------------ C

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void C_TheMark() => Measure("C mark", 12, contacts =>
    {
        string folder = contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!;
        string id = string.Empty;

        Dictionary<string, object?> Marks()
        {
            object?[] row = FolderRow(contacts, folder, id, "LastModificationTime", LiveContacts.LastChange);
            return contacts.With(Hub, id, i =>
            {
                DateTime? property = LiveContacts.MapiProperty(i, LiveContacts.LastChange) as DateTime?;
                DateTime? table = row[1] as DateTime?;
                return new Dictionary<string, object?>
                {
                    ["item, LastModificationTime"] = Exact(LiveContacts.GetProperty(i, "LastModificationTime")),
                    ["item, MAPI property"] = Exact(property),
                    ["table, by name"] = Exact(row[0]),
                    ["table, MAPI property"] = Exact(row[1]),
                    ["table and item differ by ticks"] = (table - property)?.Ticks,
                };
            });
        }

        void Act(string step, Action<Dictionary<string, object?>> action) => Step(step, seen =>
        {
            action(seen);
            seen["marks"] = Marks();
        });

        void RightAfter(Dictionary<string, object?> seen, object item) =>
            seen["on the item right after its save"] = Exact(LiveContacts.MapiProperty(item, LiveContacts.LastChange));

        Act("made", seen => id = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld")), afterSave: i => RightAfter(seen, i)));
        Act("changed", seen => _ = contacts.Change(Hub, id, i => LiveContacts.SetProperty(i, "JobTitle", "Tester"), i => RightAfter(seen, i)));
        Act("saved with nothing touched", seen => _ = contacts.Change(Hub, id, _ => { }, i => RightAfter(seen, i)));
        Act("read whole", _ => contacts.Read(Hub, id));
        Act("written to a file", _ => contacts.SaveToFile(Hub, id, NewFile("mark.msg")));
        Act("a minute later", _ => Thread.Sleep(TimeSpan.FromSeconds(60)));
        Step("ten changes in a row", seen =>
        {
            List<DateTime> marks = new();
            for (int n = 0; n < 10; n++)
            {
                _ = contacts.Change(Hub, id, i => LiveContacts.SetProperty(i, "JobTitle", "Tester " + n));
                marks.Add(contacts.Read(Hub, id).MarkUtc ?? throw new InvalidOperationException("No mark."));
            }

            seen["different marks"] = marks.Distinct().Count();
            seen["marks"] = marks.Select(m => Exact(m)).ToArray();
        });
        Act("moved to another folder", _ =>
        {
            folder = contacts.MakeFolder(Hub, "Marks");
            id = contacts.Move(Hub, id, Hub, folder);
        });
    });

    // ------------------------------------------------------------------ D

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void D_Moves() => Measure("D move", 12, contacts =>
    {
        string store = Hub;
        string id = string.Empty;
        FullContact before = null!;
        Step("a full contact made", seen =>
        {
            id = Samples.MakeFull(contacts, Hub);
            before = Samples.ReadFull(contacts, Hub, id);
            seen["fields"] = before.Contact.Values.Count;
            seen["rest"] = before.Rest;
        });

        void Act(string step, string to, Func<string> targetFolder) => Step(step, seen =>
        {
            string old = id;
            string from = store;
            id = contacts.Move(store, id, to, targetFolder());
            store = to;
            seen["same entry id"] = string.Equals(old, id, StringComparison.OrdinalIgnoreCase);
            seen["the old entry id opens"] = contacts.Opens(from, old);
            Compare(seen, before, Samples.ReadFull(contacts, store, id));
        });

        Act("to another contacts folder", Hub, () => contacts.MakeFolder(Hub, "Moves"));
        Act("to Deleted Items", Hub, () => contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder)!);
        Act("back to Contacts", Hub, () => contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!);
        IReadOnlyList<string> others = contacts.WritableStores().Where(s => !LiveStoreWriteGuard.Allowlist.IsHub(s)).ToList();
        if (others.Count == 0)
        {
            Step("to another store", seen => seen["not measured"] = "no other store of this profile may get a contact from a test");
        }

        foreach (string other in others)
        {
            Act("to another store, " + contacts.Describe(other), other, () => contacts.DefaultFolderId(other, LiveContacts.ContactsFolder)!);
            Act("back from it", Hub, () => contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!);
        }
    });

    // ------------------------------------------------------------------ E

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "InteractiveDesktop")]
    public void E_TheSameContactTwice() => Measure("E duplicate", 8, contacts =>
    {
        Dictionary<string, string> values = Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com"), ("MobileTelephoneNumber", "+1 206 555 0123"));
        foreach (string step in new[] { "the first", "the same again", "the same a third time" })
        {
            Step(step, seen =>
            {
                using Q149WindowWatch windows = new(LiveOutlookRestart.OutlookProcessIds()[0]);
                Stopwatch save = new();
                _ = contacts.Create(Hub, values, beforeSave: _ => save.Start(), afterSave: _ => save.Stop());

                // A window Outlook opens for the save can come after the call returned.
                Thread.Sleep(TimeSpan.FromSeconds(3));
                seen["save took ms"] = save.ElapsedMilliseconds;
                seen["windows shown"] = windows.Shows;
                seen["window events"] = windows.Events;
            });
        }

        Step("how many there are", seen => seen["contacts"] = contacts.Contacts().Items.Count);
    });

    // ------------------------------------------------------------------ F

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void F_ThePicture() => Measure("F picture", 10, contacts =>
    {
        string small = Samples.Picture("small.png", 40);
        string other = Samples.Picture("other.png", 200);
        string large = LargePicture();
        string text = NewFile("note.txt");
        File.WriteAllText(text, "Made up.");
        string id = string.Empty;

        void Look(Dictionary<string, object?> seen, string set) => _ = contacts.With(Hub, id, i =>
        {
            seen["HasPicture"] = Refusable(() => LiveContacts.GetProperty(i, "HasPicture"));
            seen["HasPicture by its MAPI property"] = LiveContacts.MapiProperty(i, HasPictureByTag);
            seen["attachments"] = LiveContacts.Attachments(i);
            seen["the picture saved as a file"] = SavePicture(i, set);
            return true;
        });

        Step("made with a picture", seen =>
        {
            id = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), (ContactFields.Photo, small)), beforeSave: i => seen["before the save"] = LiveContacts.Attachments(i));
            Look(seen, small);
        });
        Step("another picture over it", seen =>
        {
            id = contacts.Change(Hub, id, i => ((dynamic)i).AddPicture(other));
            Look(seen, other);
        });
        Step("a file beside it", seen =>
        {
            id = contacts.Change(Hub, id, Samples.AttachText);
            Look(seen, other);
        });
        Step("a large picture over it", seen =>
        {
            id = contacts.Change(Hub, id, i => ((dynamic)i).AddPicture(large));
            Look(seen, large);
        });
        Step("the picture taken away", seen =>
        {
            id = contacts.Change(Hub, id, i => ((dynamic)i).RemovePicture());
            Look(seen, large);
        });
        Step("a text file given as a picture", seen => seen["answer"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld")), i => Refusable(() =>
        {
            ((dynamic)i).AddPicture(text);
            return "taken";
        })));
        Step("a file that is not there given as a picture", seen => seen["answer"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld")), i => Refusable(() =>
        {
            ((dynamic)i).AddPicture(NewFile("missing.png"));
            return "taken";
        })));
    });

    private object SavePicture(object item, string set)
    {
        if (Samples.PictureOf(item) is not byte[] saved)
        {
            return "no attachment is marked as the picture";
        }

        return new Dictionary<string, object?>
        {
            ["bytes"] = saved.Length,
            ["first bytes"] = Hex.Upper(saved.Take(4).ToArray()),
            ["the bytes that were set"] = new FileInfo(set).Length,
            ["the same bytes"] = saved.AsSpan().SequenceEqual(File.ReadAllBytes(set)),
        };
    }

    // ------------------------------------------------------------------ G

    [Fact]
    [Trait("Requires", "PstStore")]
    public void G_TheWholeCopy() => Measure("G whole copy", 10, contacts =>
    {
        string folder = contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!;
        Step("a full contact written, deleted, put back", seen =>
        {
            string id = Samples.MakeFull(contacts, Hub);
            RoundTrip(contacts, seen, id, folder);
        });
        Step("a group written, deleted, put back", seen =>
        {
            string id = contacts.Create(Hub, Values(
                (ContactFields.GroupName, "Voorbeelden"),
                (ContactFields.Members, "Anna Voorbeeld <anna@example.com>\nberta@example.com"),
                ("Body", "Notes of the group"),
                ("Categories", "One")));
            RoundTrip(contacts, seen, id, folder);
        });
    });

    private void RoundTrip(LiveContacts contacts, Dictionary<string, object?> seen, string id, string folder)
    {
        FullContact before = Samples.ReadFull(contacts, Hub, id);
        string file = NewFile("whole-" + id[^8..] + ".msg");
        contacts.SaveToFile(Hub, id, file);
        seen["bytes"] = new FileInfo(file).Length;
        seen["file free after it was written, ms"] = FreeAfter(file);
        _ = LiveOutlookTestMailer.DeleteItemByEntryId(Hub, id, contacts.Marker);

        string back = contacts.PutBackFromFile(file, Hub, folder, opened =>
        {
            seen["different on the item opened from the file"] = LiveContactRules.Differences(before.Contact.Values, contacts.ReadItem(opened).Values);
            seen["file free while the item is open"] = IsFree(file);
        });
        seen["file free after the item was let go, ms"] = FreeAfter(file);
        seen["same entry id"] = string.Equals(id, back, StringComparison.OrdinalIgnoreCase);
        seen["same mark"] = contacts.Read(Hub, back).MarkUtc == before.Contact.MarkUtc;
        Compare(seen, before, Samples.ReadFull(contacts, Hub, back));
    }

    // ------------------------------------------------------------------ H

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void H_Groups() => Measure("H group", 10, contacts =>
    {
        foreach (string member in new[] { "anna@example.com", "Anna Voorbeeld <anna@example.com>", "\"Voorbeeld, Anna\" <anna@example.com>", "Anna Voorbeeld" })
        {
            Step("a recipient made of " + member, seen =>
            {
                using ComScope com = new();
                dynamic recipient = com.Keep(contacts.Recipient(member));
                seen["resolved"] = (bool)recipient.Resolved;
                seen["name"] = (string?)recipient.Name;
                seen["address"] = Refusable(() => (string?)recipient.Address);
            });
        }

        void Remove(object group, string member)
        {
            using ComScope com = new();
            ((dynamic)group).RemoveMember(com.Keep(contacts.Recipient(member)));
        }

        Stages(
            contacts,
            "members added one by one",
            Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "Anna Voorbeeld <anna@example.com>\nberta@example.com\nCarla <carla@example.com>")),
            Group,
            ("the first was added again", i => contacts.AddMember(i, "anna@example.com")),
            ("the first was removed by its address", i => Remove(i, "anna@example.com")),
            ("the second was removed by the member itself", i =>
            {
                using ComScope com = new();
                ((dynamic)i).RemoveMember(com.Keep(((dynamic)i).GetMember(1)));
            }),
            ("the group got another name", i => LiveContacts.SetProperty(i, ContactFields.GroupName, "Andere voorbeelden")));
        Step("one removed that is not in it", seen => seen["answer"] =
            contacts.Unsaved(Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "anna@example.com")), i => Refusable(() =>
            {
                Remove(i, "nobody@example.com");
                return "taken";
            })));
        Stages(
            contacts,
            "members added together",
            Values((ContactFields.GroupName, "Voorbeelden")),
            Group,
            ("two were added through the recipients of a mail", i => AddTogether(contacts, i, "Anna Voorbeeld <anna@example.com>", "berta@example.com")));
        Stages(
            contacts,
            "a hundred members",
            Values((ContactFields.GroupName, "Honderd")),
            i => new Dictionary<string, object?> { ["members"] = (int)((dynamic)i).MemberCount },
            ("a hundred were added together", i => AddTogether(contacts, i, Enumerable.Range(1, 100).Select(n => "member" + n + "@example.com").ToArray())));
        Step("what Outlook itself shows of a group", seen =>
        {
            string id = contacts.Create(Hub, Values((ContactFields.GroupName, "Voorbeelden"), ("Body", "Notes"), ("Categories", "One"), ("Sensitivity", "private")));
            TestContactReading group = contacts.Read(Hub, id);
            seen["fields"] = group.Values;
            seen["unread"] = group.Unread;
            seen["subject"] = group.Subject;
        });
    });

    private static object Group(object group)
    {
        List<object> members = new();
        int count = (int)((dynamic)group).MemberCount;
        for (int n = 1; n <= count; n++)
        {
            using ComScope com = new();
            dynamic member = com.Keep(((dynamic)group).GetMember(n));
            members.Add(new Dictionary<string, object?>
            {
                ["name"] = Refusable(() => (string?)member.Name),
                ["address"] = Refusable(() => (string?)member.Address),
                ["type"] = Refusable(() =>
                {
                    using ComScope entry = new();
                    return (string?)entry.Keep(member.AddressEntry).Type;
                }),
            });
        }

        return new Dictionary<string, object?> { ["name"] = LiveContacts.GetProperty(group, ContactFields.GroupName), ["members"] = members };
    }

    /// <summary><c>AddMembers</c> takes a Recipients collection, and only a mail has one to give: this one is never saved.</summary>
    private static void AddTogether(LiveContacts contacts, object group, params string[] members)
    {
        using ComScope com = new();
        dynamic mail = com.Keep(contacts.App.CreateItem(0));
        try
        {
            dynamic together = com.Keep(mail.Recipients);
            foreach (string member in members)
            {
                com.Keep(together.Add(member));
            }

            together.ResolveAll();
            ((dynamic)group).AddMembers(together);
        }
        finally
        {
            mail.Close(1);
        }
    }

    // ------------------------------------------------------------------ I

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void I_TimesAndTheTable() => Measure("I time", 20, contacts =>
    {
        const int Many = 50;
        string folder = contacts.MakeFolder(Hub, "Times");
        List<string> ids = new();
        Step(Many + " of each", seen =>
        {
            Dictionary<string, string> values = Values(
                ("FullName", "Anna Voorbeeld"), ("CompanyName", "Voorbeeld BV"), ("JobTitle", "Tester"), ("Email1Address", "anna@example.com"),
                ("MobileTelephoneNumber", "+1 206 555 0123"), ("BusinessTelephoneNumber", "020 7946 0123"), ("BusinessAddressStreet", "Dorpsstraat 1"),
                ("BusinessAddressCity", "Voorbeeldstad"), ("Categories", "One"), ("Body", "Notes"));
            void Time(string what, Action<int> work)
            {
                Stopwatch watch = Stopwatch.StartNew();
                for (int n = 0; n < Many; n++)
                {
                    work(n);
                }

                seen["ms for one " + what] = Math.Round(watch.Elapsed.TotalMilliseconds / Many, 1);
            }

            string contactsFolder = contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!;
            Time("create, ten fields", _ => ids.Add(contacts.Create(Hub, values, contactsFolder)));
            Time("read, every field by name", n => _ = contacts.Read(Hub, ids[n]));
            Time("change of one field", n => _ = contacts.Change(Hub, ids[n], i => LiveContacts.SetProperty(i, "JobTitle", "Tester 2")));
            Time("whole copy to a file", n => contacts.SaveToFile(Hub, ids[n], NewFile("copy" + n + ".msg")));
            Time("move", n => ids[n] = contacts.Move(Hub, ids[n], Hub, folder));
        });
        TheTable(contacts, folder);
    });

    private void TheTable(LiveContacts contacts, string folderId)
    {
        ContactField[] fields = ContactFields.All.Where(f => f.Name != ContactFields.Members).ToArray();
        List<string> byName = new();
        using ComScope com = new();
        object folder = com.Keep(contacts.Folder(Hub, folderId));
        Step("which columns a table takes by name", seen =>
        {
            dynamic columns = com.Keep(contacts.Table(com, folder).Columns);
            Dictionary<string, string> refused = new();
            foreach (ContactField field in fields)
            {
                try
                {
                    com.Keep(columns.Add(field.Name));
                    byName.Add(field.Name);
                }
                catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                {
                    refused[field.Name] = ComObjects.DescribeFailure(ex);
                }
            }

            seen["taken"] = byName;
            seen["refused"] = refused;
        });
        Step("the time of a list", seen =>
        {
            string[] listed = byName.Where(n => ContactFields.Find(n)!.Listed).ToArray();
            Stopwatch watch = Stopwatch.StartNew();
            seen["rows"] = contacts.ReadTable(folder, listed).Count;
            seen["columns"] = listed.Length;
            seen["ms, row by row"] = watch.ElapsedMilliseconds;
            watch.Restart();
            using ComScope table = new();
            Array block = (Array)contacts.Table(table, folder, listed).GetArray(500);
            seen["ms, GetArray"] = watch.ElapsedMilliseconds;
            seen["GetArray gives"] = block.GetType().Name + " " + string.Join(" x ", Enumerable.Range(0, block.Rank).Select(block.GetLength));
        });

        Dictionary<string, string> full = Filled();
        string filled = contacts.Create(Hub, full, folderId);
        string bare = contacts.Create(Hub, Values(("FullName", "Berta Voorbeeld")), folderId);
        string group = contacts.Create(Hub, Values((ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "anna@example.com")), folderId);
        IReadOnlyDictionary<string, string> onItem = contacts.Read(Hub, filled).Values;
        Step("values by name", seen => Columns(seen, byName.ToArray(), byName.ToArray()));
        Step("columns by their MAPI address", seen => Columns(seen, TableAddresses.Keys.ToArray(), TableAddresses.Values.ToArray()));

        void Columns(Dictionary<string, object?> seen, string[] names, string[] columns)
        {
            List<string> taken = new();
            Dictionary<string, string> refused = new();
            Dictionary<string, List<string>> empty = new();
            List<string> different = new();
            for (int n = 0; n < names.Length; n++)
            {
                try
                {
                    ContactField field = ContactFields.Find(names[n])!;
                    object? value = FolderRow(contacts, folderId, filled, columns[n])[0];
                    string? text = value is string[] several ? string.Join(", ", several) : LiveContactRules.ToText(field, value);
                    if (!string.Equals(text, onItem.GetValueOrDefault(field.Name), StringComparison.Ordinal))
                    {
                        different.Add(field.Name + ": " + Shown(value));
                    }

                    foreach ((string who, string id) in new[] { ("contact", bare), ("group", group) })
                    {
                        string kind = who + ", " + Shown(FolderRow(contacts, folderId, id, columns[n])[0]);
                        if (!empty.TryGetValue(kind, out List<string>? held))
                        {
                            empty[kind] = held = new List<string>();
                        }

                        held.Add(field.Name);
                    }

                    taken.Add(field.Name);
                }
                catch (Exception ex) when (ComObjects.IsCallFailure(ex))
                {
                    refused[names[n]] = ComObjects.DescribeFailure(ex);
                }
            }

            seen["taken"] = taken.Count;
            seen["refused"] = refused;
            seen["the table gives something else than the item"] = different;
            seen["what a contact with a name alone, and a group, give"] = empty;
        }
    }

    private object?[] FolderRow(LiveContacts contacts, string folderId, string entryId, params string[] columns)
    {
        using ComScope com = new();
        object folder = com.Keep(contacts.Folder(Hub, folderId));
        return contacts.ReadTable(folder, columns.Prepend("EntryID").ToArray())
            .Single(r => string.Equals(r[0] as string, entryId, StringComparison.OrdinalIgnoreCase))
            .Skip(1)
            .ToArray();
    }

    // ------------------------------------------------------------------ J: what the first run left open

    [Fact]
    [Trait("Requires", "PstStore")]
    public void J_BirthdaysDeletedAndPutBack() => Measure("J birthday", 15, contacts =>
    {
        string folder = contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!;
        string deletedItems = contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder)!;
        string[] places = { folder, contacts.DefaultFolderId(Hub, LiveContacts.CalendarFolder)!, deletedItems };
        HashSet<string> atTheStart = Everything().Select(i => i.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);

        IEnumerable<(string Id, string Text)> Everything()
        {
            foreach (string place in places)
            {
                using ComScope com = new();
                dynamic table = com.Keep(((dynamic)com.Keep(contacts.Folder(Hub, place))).GetTable());
                while (!(bool)table.EndOfTable)
                {
                    dynamic row = com.Keep(table.GetNextRow());
                    string id = (string)row["EntryID"];
                    yield return (id, new[] { "contacts", "calendar", "deleted items" }[Array.IndexOf(places, place)] + ": "
                        + (string?)row["MessageClass"] + " '" + (string?)row["Subject"] + "' " + id[^12..]);
                }
            }
        }

        void Look(Dictionary<string, object?> seen, string id)
        {
            seen["new"] = Everything().Where(i => !atTheStart.Contains(i.Id)).Select(i => i.Text).ToArray();
            seen["the contact"] = Refusable(() => contacts.With(Hub, id, i => (object)new Dictionary<string, object?>
            {
                ["id"] = id[^12..],
                ["class"] = LiveContacts.GetProperty(i, "MessageClass"),
                ["fields"] = Fields("Subject", "FullName", "Suffix", "FileAs", "Birthday", "Email1Address")(i),
                ["birthday link"] = LiveContacts.LinkId(i, LiveContacts.BirthdayLink)?[^12..],
            }));
        }

        string Made() => contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com"), ("Birthday", "1980-04-12")));
        string id = string.Empty;

        void Act(string step, Func<string> action) => Step(step, seen =>
        {
            id = action();
            Look(seen, id);
        });

        Act("one made", Made);
        Act("moved to Deleted Items", () => contacts.Move(Hub, id, Hub, deletedItems));
        Act("moved back", () => contacts.Move(Hub, id, Hub, folder));
        Act("saved after that", () => contacts.Change(Hub, id, i => LiveContacts.SetProperty(i, "JobTitle", "Tester")));
        Act("another one made", Made);
        Act("deleted as Outlook does it", () =>
        {
            _ = LiveOutlookTestMailer.DeleteItemByEntryId(Hub, id, contacts.Marker);
            return id;
        });
        string file = NewFile("birthday-j.msg");
        Act("a third one made, and written to a file", () =>
        {
            string made = Made();
            contacts.SaveToFile(Hub, made, file);
            return made;
        });
        Act("put back from its file, moved", () => contacts.PutBackFromFile(file, Hub, folder));
        Act("put back from its file, as a template", () => FromTemplate(contacts, file, folder));
    });

    /// <summary>A contact made of a .msg file in the way Outlook makes one of a template, saved in the folder.</summary>
    private string FromTemplate(LiveContacts contacts, string file, string folderId)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Contact, "make a contact of a template");
        using ComScope com = new();
        dynamic item = com.Keep(contacts.App.CreateItemFromTemplate(file, com.Keep(contacts.Folder(Hub, folderId))));
        item.Save();
        return (string)item.EntryID;
    }

    [Fact]
    [Trait("Requires", "PstStore")]
    public void K_ThePartsOfAWholeCopy() => Measure("K parts", 12, contacts =>
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Contact, "put a contact back from a file");
        string folder = contacts.DefaultFolderId(Hub, LiveContacts.ContactsFolder)!;
        byte[] rtf = Encoding.ASCII.GetBytes(@"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\f0 Plain and {\b bold}.\par}");
        foreach ((string part, Action<object> put) in new (string, Action<object>)[]
        {
            ("notes with formatting, set by name", i => LiveContacts.SetProperty(i, "RTFBody", rtf)),
            ("notes with formatting, set dynamically", i => ((dynamic)i).RTFBody = rtf),
            ("notes with formatting that Outlook wrote", i =>
            {
                LiveContacts.SetProperty(i, "Body", "Made up notes");
                LiveContacts.SetProperty(i, "RTFBody", LiveContacts.GetProperty(i, "RTFBody"));
            }),
            ("a file", Samples.AttachText),
            ("a property of a person's own", i =>
            {
                using ComScope com = new();
                dynamic property = com.Keep(com.Keep(((dynamic)i).UserProperties).Add("OutlookAITest", 1, false));
                property.Value = "kept";
            }),
            ("a property of a person's own, without the third argument", i =>
            {
                using ComScope com = new();
                dynamic property = com.Keep(com.Keep(((dynamic)i).UserProperties).Add("OutlookAITest", 1));
                property.Value = "kept";
            }),
        })
        {
            Stages(contacts, part + ", before the first save", Values(("FullName", "Anna Voorbeeld"), ("Body", "Notes")), i => (string?)LiveContacts.GetProperty(i, "Body"), ("it was put in", put));
            Step(part + ", on one not saved", seen => seen["answer"] = contacts.Unsaved(Values(("FullName", "Anna Voorbeeld")), i => Refusable(() =>
            {
                put(i);
                return "taken";
            })));
        }

        Dictionary<string, string> contact = Values(
            ("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com"), ("MobileTelephoneNumber", "020 7946 0123"), ("Body", "Notes"),
            ("Children", "One, Two"), (ContactFields.Photo, Samples.Picture("k.png", 40)));
        Dictionary<string, string> group = Values(
            (ContactFields.GroupName, "Voorbeelden"), (ContactFields.Members, "Anna Voorbeeld <anna@example.com>\nberta@example.com"), ("Body", "Notes"), ("Categories", "One"));
        foreach ((string who, Dictionary<string, string> values) in new[] { ("a contact", contact), ("a group", group) })
        {
            string id = string.Empty;
            FullContact before = null!;
            string file = NewFile("k-" + who[2..] + ".msg");
            Step(who + " made and written to a file", seen =>
            {
                id = contacts.Create(Hub, values);
                before = Samples.ReadFull(contacts, Hub, id);
                contacts.SaveToFile(Hub, id, file);
            });
            foreach ((string way, Func<string> back) in new (string, Func<string>)[]
            {
                ("moved", () => contacts.PutBackFromFile(file, Hub, folder)),
                ("as a template", () => FromTemplate(contacts, file, folder)),
                ("copied, then moved", () =>
                {
                    using ComScope com = new();
                    dynamic copy = com.Keep(com.Keep(contacts.Session.OpenSharedItem(file)).Copy());
                    return (string)com.Keep(copy.Move(com.Keep(contacts.Folder(Hub, folder)))).EntryID;
                }),
                ("saved", () =>
                {
                    using ComScope com = new();
                    dynamic item = com.Keep(contacts.Session.OpenSharedItem(file));
                    item.Save();
                    return (string)item.EntryID;
                }),
            })
            {
                Step(who + " put back from its file, " + way, seen =>
                {
                    FullContact after = Samples.ReadFull(contacts, Hub, back());
                    seen["in the folder"] = string.Equals(after.FolderId, folder, StringComparison.OrdinalIgnoreCase);
                    Compare(seen, before, after);
                });
            }

            Step(who + " to Deleted Items and back", seen =>
            {
                string there = contacts.Move(Hub, id, Hub, contacts.DefaultFolderId(Hub, LiveContacts.DeletedItemsFolder)!);
                string back = contacts.Move(Hub, there, Hub, folder);
                seen["same entry id there and back"] = new[] { id == there, id == back };
                Compare(seen, before, Samples.ReadFull(contacts, Hub, back));
            });
        }
    });

    [Fact]
    [Trait("Requires", "PstStore")]
    public void L_NamesShownWithAddresses_AndPictures() => Measure("L names and pictures", 8, contacts =>
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Contact, "save a contact twice");
        void Both(object i, string address, string name)
        {
            LiveContacts.SetProperty(i, "Email1Address", address);
            LiveContacts.SetProperty(i, "Email1DisplayName", name);
        }

        Stages(
            contacts,
            "the name shown with an address",
            Values(("FullName", "Anna Voorbeeld"), ("Email1Address", "anna@example.com"), ("Email1DisplayName", "Anna at work")),
            Email,
            ("the name was set again", i => LiveContacts.SetProperty(i, "Email1DisplayName", "Anna at work")),
            ("another field was saved", i => LiveContacts.SetProperty(i, "JobTitle", "Tester")),
            ("both were set", i => Both(i, "berta@example.com", "Berta at work")),
            ("the name was set again after that", i => LiveContacts.SetProperty(i, "Email1DisplayName", "Berta at work")),
            ("both were emptied", i => Both(i, string.Empty, string.Empty)),
            ("both were set anew", i => Both(i, "carla@example.com", "Carla at work")));
        Step("saved twice in one go", seen =>
        {
            string id = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld")));
            _ = contacts.Change(Hub, id, i =>
            {
                Both(i, "anna@example.com", "Anna at work");
                ((dynamic)i).Save();
                seen["after the first save"] = Email(i);
                LiveContacts.SetProperty(i, "Email1DisplayName", "Anna at work");
            });
            seen["after the second"] = contacts.With(Hub, id, Email);
        });
        Step("Outlook's own picture put in again", seen =>
        {
            string id = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), (ContactFields.Photo, Samples.Picture("l.png", 40))));
            byte[] first = contacts.With(Hub, id, i => Samples.PictureOf(i))!;
            string own = NewFile("own.jpg");
            File.WriteAllBytes(own, first);
            _ = contacts.Change(Hub, id, i => ((dynamic)i).AddPicture(own));
            byte[] second = contacts.With(Hub, id, i => Samples.PictureOf(i))!;
            seen["the same bytes"] = first.AsSpan().SequenceEqual(second);
            seen["bytes"] = new[] { first.Length, second.Length };
        });
        Step("a small picture as a JPEG file", seen =>
        {
            string id = contacts.Create(Hub, Values(("FullName", "Anna Voorbeeld"), (ContactFields.Photo, NewFile("own.jpg"))));
            seen["the same bytes"] = File.ReadAllBytes(NewFile("own.jpg")).AsSpan().SequenceEqual(contacts.With(Hub, id, i => Samples.PictureOf(i)));
        });
    });

    // ------------------------------------------------------------------ a full contact

    private static void Compare(Dictionary<string, object?> seen, FullContact before, FullContact after)
    {
        seen["different fields"] = LiveContactRules.Differences(before.Contact.Values, after.Contact.Values);
        seen["different beside the fields"] = before.DifferentBesideTheFields(after);
        seen["mark moved by ms"] = (after.Contact.MarkUtc - before.Contact.MarkUtc)?.TotalMilliseconds;
    }

    // ------------------------------------------------------------------ files

    private string NewFile(string name) => Path.Combine(_fixture.Files, name);

    /// <summary>A bitmap of 800 by 600, about 1.4 MB: larger than Outlook shows a contact's picture.</summary>
    private string LargePicture()
    {
        const int Width = 800;
        const int Height = 600;
        const int Pixels = 54;
        byte[] bytes = new byte[Pixels + (Width * Height * 3)];
        using (BinaryWriter writer = new(new MemoryStream(bytes)))
        {
            writer.Write((byte)'B');
            writer.Write((byte)'M');
            foreach (int value in new[] { bytes.Length, 0, Pixels, 40, Width, Height, 1 | (24 << 16), 0, Width * Height * 3, 2835, 2835, 0, 0 })
            {
                writer.Write(value);
            }

            for (int n = 0; n < Width * Height * 3; n++)
            {
                writer.Write((byte)(n / 97));
            }
        }

        string path = NewFile("large.bmp");
        File.WriteAllBytes(path, bytes);
        return path;
    }

    private static bool IsFree(string path)
    {
        try
        {
            using FileStream stream = new(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            return true;
        }
        catch (IOException)
        {
            return false;
        }
    }

    /// <summary>How long until nobody holds the file, in milliseconds; null when it is still held after half a minute.</summary>
    private static long? FreeAfter(string path)
    {
        Stopwatch watch = Stopwatch.StartNew();
        while (watch.Elapsed < TimeSpan.FromSeconds(30))
        {
            if (IsFree(path))
            {
                return watch.ElapsedMilliseconds;
            }

            Thread.Sleep(100);
        }

        return null;
    }

    // ------------------------------------------------------------------ steps

    /// <summary>One question: its steps on one Outlook thread, then everything of it removed, then the verdict.</summary>
    private void Measure(string question, int minutes, Action<LiveContacts> ask)
    {
        if (!LiveTierRunPlan.SelectsOnly(LiveTierRunPlan.Current, LiveCollections.Contacts))
        {
            _output.WriteLine(LiveContactFixture.NotRunLine);
            return;
        }

        _fixture.Begin(_output);
        _question = question;
        using (new ContactDialogWatch(dialog => _fixture.Write(new Dictionary<string, object?>
        {
            ["question"] = _question,
            ["step"] = "a dialog of Outlook stood for five seconds and was closed",
            ["dialog"] = dialog,
        })))
        {
            Step("all of it", _ => LiveContacts.Run(
                _fixture.Settings,
                _fixture.Marker,
                contacts =>
                {
                    Surroundings(contacts);
                    ask(contacts);
                    return true;
                },
                TimeSpan.FromMinutes(minutes)));
            Step("the cleanup", seen =>
            {
                int left = LiveContacts.RemoveAll(_fixture.Settings, _fixture.Marker);
                seen["left"] = left;
                Assert.True(left == 0, "Something of this question is still there after the cleanup.");
            });
        }

        Assert.True(_failed.Count == 0, _failed.Count + " step(s) could not be answered or left something behind:\n" + string.Join("\n", _failed));
    }

    /// <summary>What the answers may depend on. No store is named.</summary>
    private void Surroundings(LiveContacts contacts) => Step("the surroundings", seen =>
    {
        using ComScope com = new();
        seen["Outlook"] = (string)contacts.App.Version;
        seen["Outlook's language"] = Refusable(() => (int)com.Keep(contacts.App.LanguageSettings).LanguageID(2));
        seen["culture"] = CultureInfo.CurrentCulture.Name;
        seen["list separator"] = CultureInfo.CurrentCulture.TextInfo.ListSeparator;
        seen["time zone"] = TimeZoneInfo.Local.Id;
        seen["stores"] = contacts.StoreNames().Select(contacts.Describe).ToArray();
        const string Locations = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Telephony\Locations";
        using RegistryKey? locations = Registry.LocalMachine.OpenSubKey(Locations);
        using RegistryKey? location = locations?.OpenSubKey("Location" + (locations.GetValue("CurrentID") ?? "0"));
        seen["Windows' own country for telephony"] = location?.GetValue("Country");
    });

    /// <summary>One step: its line is written whether it could be answered or not, and the next one runs.</summary>
    private void Step(string step, Action<Dictionary<string, object?>> work)
    {
        Dictionary<string, object?> seen = new() { ["question"] = _question, ["step"] = step };
        Stopwatch watch = Stopwatch.StartNew();
        try
        {
            work(seen);
        }
        catch (Exception ex)
        {
            Exception reason = ex is InvalidOperationException && ex.InnerException != null ? ex.InnerException : ex;
            string why = ComObjects.IsCallFailure(reason) ? ComObjects.DescribeFailure(reason) + " " + reason.Message : reason.GetType().Name + ": " + reason.Message;
            seen["failed"] = why;
            _failed.Add(step + ": " + why);
        }

        seen["ms"] = watch.ElapsedMilliseconds;
        _fixture.Write(seen);
    }

    /// <summary>
    /// A contact made with these values and looked at before its save, right after it and opened again; then each later change,
    /// saved, and looked at opened again.
    /// </summary>
    private void Stages(LiveContacts contacts, string step, Dictionary<string, string> values, Func<object, object?> look, params (string Name, Action<object> Change)[] later)
    {
        Step(step, seen =>
        {
            string id = contacts.Create(Hub, values, null, i => seen["before the save"] = look(i), i => seen["after the save"] = look(i));
            seen["opened again"] = contacts.With(Hub, id, look);
            foreach ((string name, Action<object> change) in later)
            {
                id = contacts.Change(Hub, id, change);
                seen["after " + name] = contacts.With(Hub, id, look);
            }
        });
    }

    /// <summary>Reads these properties by name; the empty ones are left out.</summary>
    private static Func<object, object?> Fields(params string[] names) => item =>
        names.Select(n => (Name: n, Value: Refusable(() => LiveContacts.GetProperty(item, n)))).Where(v => v.Value is not (null or "")).ToDictionary(v => v.Name, v => v.Value);

    /// <summary>What a call gives, or Outlook's refusal, which is an answer too.</summary>
    private static object? Refusable(Func<object?> call)
    {
        try
        {
            return call();
        }
        catch (Exception ex) when (ComObjects.IsCallFailure(ex))
        {
            return "refused: " + ComObjects.DescribeFailure(ex);
        }
    }

    private static string? Exact(object? moment) => moment is DateTime at ? at.ToString("yyyy-MM-ddTHH:mm:ss.fffffff", CultureInfo.InvariantCulture) : null;

    private static string Shown(object? value) => value switch
    {
        null => "nothing",
        "" => "an empty text",
        string[] several => "texts '" + string.Join("' '", several) + "'",
        DateTime at => "date " + Exact(at),
        _ => value.GetType().Name + " '" + Convert.ToString(value, CultureInfo.InvariantCulture) + "'",
    };
}
