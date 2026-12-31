// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The count guard over contacts and calendars: what it refuses (<see cref="StoreCountTripwire.Evaluate"/>) and how it
/// reads them (<see cref="LiveOutlookTestMailer.CollectMailFolderCensus"/>), over made-up folders.
/// </summary>
public sealed class ContactsCensusTests
{
    private const string Hub = "hub@example.test";
    private const string Bystander = "bystander@example.test";
    private const string Contacts = "Contacts";
    private const string Calendar = "Calendar";

    // ------------------------------------------------------------------ the rule

    private static CensusItem Contact(string id, string state = "1/100", bool tagged = false) => new(id, null, tagged, state);

    private static FolderCensus ContactsOf(params CensusItem[] items) => FolderCensus.WithItems(items, CensusFolderKind.Contacts);

    private static FolderCensus CalendarOf(params string[] ids)
    {
        return FolderCensus.WithItems(ids.Select(id => new CensusItem(id, null, false)).ToList(), CensusFolderKind.Calendar);
    }

    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Census(string store, params (string Folder, FolderCensus Held)[] folders)
    {
        return new Dictionary<string, IReadOnlyDictionary<string, FolderCensus>>(StringComparer.OrdinalIgnoreCase)
        {
            [store] = folders.ToDictionary(f => f.Folder, f => f.Held, StringComparer.Ordinal),
        };
    }

    private static TripwireVerdict Judge(string store, string folder, FolderCensus before, FolderCensus after)
    {
        return StoreCountTripwire.Evaluate(Census(store, (folder, before)), Census(store, (folder, after)), Hub);
    }

    [Fact]
    public void AContactThatIsGone_FailsTheRun_AlsoWhenAnotherArrives()
    {
        TripwireVerdict verdict = Judge(
            Bystander, Contacts, ContactsOf(Contact("the-one-that-goes"), Contact("b")), ContactsOf(Contact("b"), Contact("c")));

        string failure = Assert.Single(verdict.Failures);
        Assert.Contains("CONTACTS REMOVED: store '" + Bystander + "' folder 'Contacts' lost 1 (2 -> 2, 1 arriving)", failure, StringComparison.Ordinal);
        Assert.DoesNotContain("the-one-that-goes", failure, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("2/100")]
    [InlineData("1/101")]
    public void AContactThatChanged_FailsTheRun_WithHowManyNeverWhich_AndThatAServerDoesItToo(string state)
    {
        TripwireVerdict verdict = Judge(
            Bystander, Contacts, ContactsOf(Contact("the-one-that-changes"), Contact("b")), ContactsOf(Contact("the-one-that-changes", state), Contact("b")));

        string failure = Assert.Single(verdict.Failures);
        Assert.Contains("CONTACTS CHANGED: store '" + Bystander + "' folder 'Contacts': 1 of 2 changed", failure, StringComparison.Ordinal);
        Assert.Contains("a program that keeps contacts in step", failure, StringComparison.Ordinal);
        Assert.Contains("fails an honest run", failure, StringComparison.Ordinal);
        Assert.DoesNotContain("the-one-that-changes", failure, StringComparison.Ordinal);
    }

    [Fact]
    public void AnAppointmentThatIsGone_FailsTheRun()
    {
        TripwireVerdict verdict = Judge(Bystander, Calendar, CalendarOf("a", "b"), CalendarOf("b"));

        Assert.Contains("APPOINTMENTS REMOVED: store '" + Bystander + "' folder 'Calendar' lost 1", Assert.Single(verdict.Failures), StringComparison.Ordinal);
    }

    [Fact]
    public void AnAppointmentOrAContactThatArrives_IsNoted()
    {
        TripwireVerdict appointment = Judge(Bystander, Calendar, CalendarOf("a"), CalendarOf("a", "b"));
        TripwireVerdict contact = Judge(Bystander, Contacts, ContactsOf(Contact("a")), ContactsOf(Contact("a"), Contact("b")));

        Assert.False(appointment.Failed);
        Assert.Contains(appointment.Notes, n => n.Contains("gained 1 appointment(s) (1 -> 2)", StringComparison.Ordinal));
        Assert.False(contact.Failed);
        Assert.Contains(contact.Notes, n => n.Contains("gained 1 contact(s) (1 -> 2)", StringComparison.Ordinal));
    }

    [Fact]
    public void AContactsFolderOrCalendarThatIsGoneOrNew_FailsTheRun()
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> one = Census(Bystander, (Contacts, ContactsOf()));
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> two = Census(Bystander, (Contacts, ContactsOf()), (Calendar, CalendarOf()));

        Assert.True(StoreCountTripwire.Evaluate(two, one, Hub).Failed);
        Assert.True(StoreCountTripwire.Evaluate(one, two, Hub).Failed);
        Assert.False(StoreCountTripwire.Evaluate(two, two, Hub).Failed);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AFolderThatWasNotListedAtOneEnd_IsNotProven(bool first)
    {
        FolderCensus counted = FolderCensus.CountOnly(1, CensusCountReason.TableUnusable, CensusFolderKind.Contacts);
        FolderCensus listed = ContactsOf(Contact("a"));

        TripwireVerdict verdict = first ? Judge(Bystander, Contacts, counted, listed) : Judge(Bystander, Contacts, listed, counted);

        Assert.Contains("NOT PROVEN", Assert.Single(verdict.Failures), StringComparison.Ordinal);
    }

    [Fact]
    public void TheHub_AndAFolderThatChangesByItself_FailNothing()
    {
        Assert.False(Judge(Hub, Contacts, ContactsOf(Contact("a")), ContactsOf()).Failed);

        TripwireVerdict own = Judge(
            Bystander, StoreCountTripwire.VolatilePrefix + "Contacts/Recipient Cache",
            FolderCensus.CountOnly(3, CensusCountReason.SelfPruningFolder, CensusFolderKind.Contacts),
            FolderCensus.CountOnly(1, CensusCountReason.SelfPruningFolder, CensusFolderKind.Contacts));
        Assert.False(own.Failed);
        Assert.Contains(own.Notes, n => n.Contains("3 -> 1", StringComparison.Ordinal));
    }

    [Fact]
    public void WhereTestsMayWriteContacts_TheirChangesFailNothing_AndTheMailIsStillJudged()
    {
        const string identity = "identity@example.test";
        static FolderCensus Mail(params string[] ids) => FolderCensus.WithItems(ids.Select(id => new CensusItem(id, null, false)).ToList());
        (string, FolderCensus)[] before = { (Contacts, ContactsOf(Contact("a"), Contact("b"))), ("Contacts/Old", ContactsOf()), (Calendar, CalendarOf("c")), ("Inbox", Mail("m")) };
        (string, FolderCensus)[] after = { (Contacts, ContactsOf(Contact("a", "2/100"))), ("Contacts/New", ContactsOf(Contact("d"))), (Calendar, CalendarOf()), ("Inbox", Mail("m")) };

        TripwireVerdict JudgeAs(string[] testContactStores, (string, FolderCensus)[] now) =>
            StoreCountTripwire.Evaluate(Census(identity, before), Census(identity, now), Hub, testContactStores: testContactStores);

        // A contact gone, one changed, an appointment gone, a folder gone and one new: five failures anywhere else.
        Assert.Equal(5, JudgeAs(new[] { Bystander }, after).Failures.Count);
        Assert.Empty(JudgeAs(new[] { identity }, after).Failures);

        after[3] = ("Inbox", Mail());
        Assert.Contains("ITEMS REMOVED", Assert.Single(JudgeAs(new[] { identity }, after).Failures), StringComparison.Ordinal);
        after[3] = ("Another mail folder", Mail("m"));
        Assert.Equal(2, JudgeAs(new[] { identity }, after).Failures.Count);
    }

    [Fact]
    public void ATaggedContactOutsideTheHubThatChanged_IsTheSuitesOwnWork()
    {
        TripwireVerdict verdict = Judge(
            Bystander, Contacts, ContactsOf(Contact("a", tagged: true)), ContactsOf(Contact("a", "2/100", tagged: true)));

        Assert.True(verdict.Failed);
        Assert.Contains("THE SUITE", verdict.Attribution!, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the reading

    private static Dictionary<string, FolderCensus> Read(StandInStore store, CensusIdentityPlan? plan = null)
    {
        Dictionary<string, FolderCensus> census = new(StringComparer.Ordinal);
        LiveOutlookTestMailer.CollectMailFolderCensus(
            store.Root, string.Empty, census, 0, new HashSet<string>(StringComparer.Ordinal), false, plan ?? CensusIdentityPlan.Baseline());
        return census;
    }

    [Fact]
    public void ContactsAndCalendars_AreListedWithTheirSubfolders_AContactWithItsLastChangeAndSize()
    {
        StandInStore store = new(Bystander);
        StandInItem contact = store.Contacts.Put("Ada Example");
        store.Contacts.Add("Suppliers", 2).Put("Example Ltd");
        store.Calendar.Add("Work", 1).Put("Meeting", "IPM.Appointment");

        Dictionary<string, FolderCensus> before = Read(store);

        Assert.Equal(CensusFolderKind.Contacts, before["Contacts"].Kind);
        Assert.Equal(1, before["Contacts/Suppliers"].Count);
        Assert.Equal(CensusFolderKind.Calendar, before["Calendar/Work"].Kind);
        Assert.Equal(CensusFolderKind.Mail, before["Inbox"].Kind);
        Assert.Null(Assert.Single(before["Calendar/Work"].Items!).State);

        contact.Size++;
        Assert.NotEqual(Assert.Single(before["Contacts"].Items!).State, Assert.Single(Read(store)["Contacts"].Items!).State);
        contact.Size--;
        contact.LastChange = contact.LastChange.AddSeconds(1);
        Assert.NotEqual(Assert.Single(before["Contacts"].Items!).State, Assert.Single(Read(store)["Contacts"].Items!).State);
    }

    [Fact]
    public void AListThatFailsOnce_IsReadAgain_AndOneThatFailsTwice_StopsTheReading()
    {
        StandInStore store = new(Bystander);
        store.Contacts.Put("Ada Example");
        store.Contacts.TableFailures = 1;
        Assert.Equal(1, Read(store)["Contacts"].Count);
        Assert.Equal(2, store.Contacts.TablesAsked);

        store.Contacts.TableFailures = 2;
        InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(() => Read(store));
        Assert.Contains("'Contacts' could not be listed in two tries", thrown.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ATableThatLeavesAContactOut_OrLacksAColumn_StopsTheReading()
    {
        StandInStore shorter = new(Bystander);
        shorter.Contacts.Put("Ada Example");
        shorter.Contacts.RowsLeftOut = 1;
        Assert.Contains("0 rows and it holds 1", Assert.Throws<InvalidOperationException>(() => Read(shorter)).Message, StringComparison.Ordinal);

        StandInStore narrower = new(Bystander);
        narrower.Contacts.RefusedColumn = "http://schemas.microsoft.com/mapi/proptag/0x30080040";
        Assert.Throws<InvalidOperationException>(() => Read(narrower));
    }

    [Fact]
    public void AFolderThatDoesNotSayWhatItHolds_StopsTheReading()
    {
        StandInStore store = new(Bystander);
        store.Root.Add("Unknown", 2).TypeFails = true;

        Assert.Contains("'Unknown' did not say what it holds", Assert.Throws<InvalidOperationException>(() => Read(store)).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHub_IsOnlyCounted_AndAFailingListStopsNothingThere()
    {
        StandInStore store = new(Hub);
        store.Contacts.Put("Ada Example");
        store.Contacts.TableFailures = 9;

        FolderCensus contacts = Read(store, CensusIdentityPlan.CountOnly())["Contacts"];

        Assert.Equal(1, contacts.Count);
        Assert.False(contacts.HasIdentities);
        Assert.Equal(0, store.Contacts.TablesAsked);
    }

    [Fact]
    public void TheContactsFoldersExchangeKeepsForItself_ChangeByThemselves()
    {
        StandInStore store = new(Bystander);
        StandInFolder hidden = store.Contacts.Add("Recipient Cache", 2);
        hidden.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x10F4000B"] = true;
        StandInFolder typed = store.Contacts.Add("Company list", 2);
        typed.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x3613001F"] = "IPF.Contact.GalContacts";
        store.Contacts.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x3613001F"] = "IPF.Contact";

        Dictionary<string, FolderCensus> census = Read(store);

        Assert.True(census["Contacts"].HasIdentities);
        Assert.False(census[StoreCountTripwire.VolatilePrefix + "Contacts/Recipient Cache"].HasIdentities);
        Assert.False(census[StoreCountTripwire.VolatilePrefix + "Contacts/Company list"].HasIdentities);
    }

    [Fact]
    public void ARowWithoutAnId_OrAContactWithoutALastChangeOrASize_IsNoReading()
    {
        DateTime changed = new(2026, 12, 28, 9, 0, 0, DateTimeKind.Unspecified);

        Assert.Null(CensusTableRow.ProjectContactOrAppointment(new object?[] { null, "x", changed, 100 }, withState: true));
        Assert.Null(CensusTableRow.ProjectContactOrAppointment(new object?[] { "a", "x", null, 100 }, withState: true));
        Assert.Null(CensusTableRow.ProjectContactOrAppointment(new object?[] { "a", "x", changed, null }, withState: true));
        Assert.NotNull(CensusTableRow.ProjectContactOrAppointment(new object?[] { "a", null, changed, 100 }, withState: true));
        Assert.NotNull(CensusTableRow.ProjectContactOrAppointment(new object?[] { "a", null, null, null }, withState: false));
    }
}
