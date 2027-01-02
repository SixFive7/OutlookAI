// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The sweep of tagged contacts, contact groups and birthdays, over a made-up mailbox: which folders it takes, what it
/// finds and deletes there, and the look into every other mailbox of the profile.
/// </summary>
public sealed class TaggedContactSweepTests
{
    private const string Hub = "hub@example.test";
    private const string Bystander = "bystander@example.test";
    private const string Identity = "identity@example.test";
    private const string Marker = "oair20261228090000";
    private const string OtherRun = "oair20261227090000";
    private const string Tag = LiveOutlookTestMailer.SubjectTag;
    private const int Contacts = LiveOutlookTestMailer.ContactsFolderId;
    private const int Calendar = LiveOutlookTestMailer.CalendarFolderId;
    private const int DeletedItems = 3;

    private static int Count(StandInStore store, int folder, string wanted = Tag) => LiveOutlookTestMailer.TaggedContacts(store.Session, store, folder, wanted).Count;

    private static int Delete(StandInStore store, int folder) => LiveOutlookTestMailer.DeleteTaggedContacts(store.Session, store, folder, Marker);

    // ------------------------------------------------------------------ which folders

    [Fact]
    public void TheHubsSweeps_TakeContactsThenTheCalendar_AndDeletedItemsLast()
    {
        foreach (int[] folders in new[]
        {
            LiveOutlookTestMailer.HubSweepFolderIdsWithArchive,
            LiveOutlookTestMailer.FoldersToSweep(null, withContacts: true).ToArray(),
        })
        {
            Assert.Equal(new[] { Contacts, Calendar, DeletedItems }, folders.TakeLast(3));
            Assert.Equal(folders.Length, folders.Distinct().Count());
        }
    }

    [Fact]
    public void WhereNoTestMayWriteContacts_NoSweepTakesContactsOrTheCalendar()
    {
        IReadOnlyList<int> byDefault = LiveOutlookTestMailer.FoldersToSweep(null, withContacts: false);
        Assert.DoesNotContain(Contacts, byDefault);
        Assert.DoesNotContain(Calendar, byDefault);
        Assert.Equal(DeletedItems, byDefault[^1]);
        Assert.Equal(new[] { 6 }, LiveOutlookTestMailer.FoldersToSweep(new[] { 6, Contacts, Calendar }, withContacts: false));
    }

    [Theory]
    [InlineData(nameof(LiveOutlookTestMailer.DeleteTaggedArtifacts))]
    [InlineData(nameof(LiveOutlookTestMailer.TextsOfTaggedArtifacts))]
    [InlineData(nameof(LiveOutlookTestMailer.CensusTaggedArtifacts))]
    public void WhetherASweepTakesContacts_IsAskedOfTheWriteGuard(string sweep)
    {
        Assert.Contains(
            IlReader.CalleesOf(typeof(LiveOutlookTestMailer).GetMethod(sweep, BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic)!),
            called => called.Name == nameof(StoreWriteAllowlist.HoldsTestContacts));
    }

    // ------------------------------------------------------------------ what carries the tag

    [Fact]
    public void AContactOrAGroup_CarriesTheTagInItsNameItsCompanyOrTheFirstLineOfItsNotes_MailInItsSubjectAlone()
    {
        static string?[] Texts(string messageClass) =>
            LiveOutlookTestMailer.TagTexts(messageClass, "subject", () => "name", () => "company", () => "first\r\nsecond").ToArray();

        Assert.Equal(new[] { "subject", "name", "company", "first" }, Texts("IPM.Contact"));
        Assert.Equal(new[] { "subject", "name", "company", "first" }, Texts("IPM.DistList"));
        Assert.Equal(new[] { "subject" }, Texts("IPM.Note"));
        Assert.Equal(new[] { "subject" }, Texts("IPM.Appointment"));
        Assert.Null(LiveOutlookTestMailer.FirstLine(null));
        Assert.Equal("one line", LiveOutlookTestMailer.FirstLine("one line"));
    }

    [Fact]
    public void TheTag_IsMatchedOrdinally_NotAsAPattern()
    {
        StandInStore store = new(Hub);
        store.Contacts.Put("Ada Example");
        store.Contacts.Put("OutlookAI-McpTest without its brackets");
        store.Contacts.Put("[outlookai-mcptest] in small letters");
        store.Contacts.Put(null);

        Assert.Equal(0, Count(store, Contacts));
    }

    // ------------------------------------------------------------------ counting and deleting

    [Fact]
    public void TaggedContactsAndBirthdays_AreFoundInTheSubfoldersToo()
    {
        StandInStore store = new(Hub);
        store.Contacts.Put("Ada Example " + Tag + Marker);
        store.Contacts.Put("Example Ltd", company: "Example Ltd " + Tag + Marker);
        store.Contacts.Put(string.Empty, body: Tag + Marker + "\r\nnotes");
        store.Contacts.Put("Ada Example", body: "notes\r\n" + Tag + Marker);
        store.Contacts.Add("Test folder", 2).Put("A group " + Tag + Marker, "IPM.DistList");
        store.Calendar.Add("Work", 1).Put("Ada Example " + Tag + Marker + "'s birthday", "IPM.Appointment");

        Assert.Equal(4, Count(store, Contacts));
        Assert.Equal(1, Count(store, Calendar));
        Assert.Equal(0, Count(store, Calendar, OtherRun));
    }

    [Fact]
    public void ATableThatTakesTheNotesByTheirNameOnly_IsStillRead()
    {
        StandInStore store = new(Hub);
        store.Contacts.Put("Ada Example", body: Tag + Marker);
        store.Contacts.RefusedColumn = "http://schemas.microsoft.com/mapi/proptag/0x1000001F";

        Assert.Equal(1, Count(store, Contacts));
    }

    [Fact]
    public void ADelete_TakesThisRunsOwn_AndLeavesAnotherRunsAndAPersons()
    {
        StandInStore store = new(Hub);
        StandInItem own = store.Contacts.Put("Ada Example " + Tag + Marker);
        StandInItem others = store.Contacts.Put("Ada Example " + Tag + OtherRun);
        StandInItem person = store.Contacts.Put("Ada Example");
        StandInItem markerAlone = store.Contacts.Put("Ada Example " + Marker);

        Assert.Equal(1, Delete(store, Contacts));

        Assert.Same(store.DeletedItems, own.Folder);
        Assert.All(new[] { others, person, markerAlone }, item => Assert.Same(store.Contacts, item.Folder));
    }

    [Fact]
    public void AContactInASubfolder_IsMovedToContactsFirst_AndDeletedThere()
    {
        StandInStore store = new(Hub);
        StandInFolder beneath = store.Contacts.Add("Test folder", 2);
        StandInItem item = beneath.Put("Ada Example " + Tag + Marker);

        Assert.Equal(1, Delete(store, Contacts));

        Assert.Empty(beneath.Held);
        Assert.Same(store.DeletedItems, item.Folder);
        Assert.Equal(0, Count(store, Contacts));
    }

    [Fact]
    public void InDeletedItems_OnlyTheContactsTheSubjectMisses_AreCountedAndPurged()
    {
        StandInStore store = new(Hub);
        StandInItem bySubject = store.DeletedItems.Put("Ada Example " + Tag + Marker);
        StandInItem byCompany = store.DeletedItems.Put("Example Ltd", company: "Example Ltd " + Tag + Marker);

        Assert.Equal(1, Count(store, DeletedItems));
        Assert.Equal(1, Delete(store, DeletedItems));

        Assert.Null(byCompany.Folder);
        Assert.Same(store.DeletedItems, bySubject.Folder);
    }

    [Theory]
    [InlineData(Contacts)]
    [InlineData(Calendar)]
    [InlineData(DeletedItems)]
    public void AFolderThatDoesNotOpenOrDoesNotRead_IsNotProvenClean_NeverZero(int folder)
    {
        StandInStore closed = new(Hub);
        closed.DoNotOpen.Add(folder);
        Assert.Throws<InvalidOperationException>(() => Count(closed, folder));
        Assert.Throws<InvalidOperationException>(() => Delete(closed, folder));

        StandInStore unread = new(Hub);
        unread.GetDefaultFolder(folder).TableFailures = 9;
        Assert.Throws<InvalidOperationException>(() => Count(unread, folder));

        StandInStore beneath = new(Hub);
        beneath.GetDefaultFolder(folder).Add("Beneath", 2).TableFailures = 9;
        if (folder != DeletedItems)
        {
            Assert.Throws<InvalidOperationException>(() => Count(beneath, folder));
        }
    }

    [Fact]
    public void ContactsOfADataFile_AreFoundByWhatItsInboxNames_AndNeverAskedForByNumber()
    {
        StandInStore store = new(Hub) { ExchangeStoreType = 3 };
        store.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x35DF0003"] = 0x3F;
        store.Contacts.Put("Ada Example " + Tag + Marker);
        Assert.Equal(0, Count(store, Contacts));

        store.Inbox.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x36D10102"] = Convert.FromHexString(store.Contacts.EntryID);
        Assert.Equal(1, Count(store, Contacts));
        Assert.DoesNotContain(Contacts, store.AskedFor);
    }

    // ------------------------------------------------------------------ every other mailbox

    /// <summary>The judgement on a guest with a hub, a watched mailbox and an identity mailbox that takes contacts.</summary>
    private static IReadOnlyList<string> Judge(Action<string> output, params ContactsElsewhere[] stores)
    {
        StoreWriteAllowlist guest = new(Hub, new[] { Identity, Bystander }, null, new[] { Bystander }, contactsInIdentityStores: true);
        return LiveArtifactSweep.JudgeContactsOutsideTheHub(stores, guest, output);
    }

    [Fact]
    public void AContactTheSweepLeftInTheIdentityMailbox_FailsTheRun_AndSaysItWasSwept()
    {
        List<string> output = new();
        string refusal = Assert.Single(Judge(output.Add, new ContactsElsewhere(Identity, 2), new ContactsElsewhere(Bystander, 0)));

        Assert.StartsWith(LiveArtifactSweep.ContactOutsideTheHub + ": 2 in '" + Identity + "'", refusal, StringComparison.Ordinal);
        Assert.Contains("still there after the sweep", refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("no test may write to", refusal, StringComparison.Ordinal);
        Assert.Equal("sweep[" + Identity + "]: taggedArtifacts=2 - contacts and calendars, after the sweep", output[0]);
        Assert.Equal("sweep[" + Bystander + "]: taggedArtifacts=0 - contacts and calendars, COUNTED, NOT SWEPT (not the hub)", output[1]);
        Assert.Empty(Judge(output.Add, new ContactsElsewhere(Identity, 0)));
    }

    [Fact]
    public void ABirthdayInAnotherMailbox_FailsTheRun_AndStaysWhereItIs()
    {
        StandInStore store = new(Bystander);
        StandInItem birthday = store.Calendar.Put("Ada Example " + Tag + Marker + "'s birthday", "IPM.Appointment");
        List<string> output = new();

        ContactsElsewhere reading = LiveOutlookTestMailer.ReadContactsOf(store, Hub, "AA")!;
        IReadOnlyList<string> refusals = Judge(output.Add, reading);

        Assert.Equal(new ContactsElsewhere(Bystander, 1), reading);
        string refusal = Assert.Single(refusals);
        Assert.StartsWith(LiveArtifactSweep.ContactOutsideTheHub + ": 1 in '" + Bystander + "'", refusal, StringComparison.Ordinal);
        Assert.Contains("in a mailbox no test may write to", refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("Ada", refusal, StringComparison.Ordinal);
        Assert.Contains(output, line => line.StartsWith("sweep[" + Bystander + "]: taggedArtifacts=1 ", StringComparison.Ordinal));
        Assert.Same(store.Calendar, birthday.Folder);
    }

    [Fact]
    public void ATaggedContactInASubfolderOfAnotherMailbox_IsFound_AndACleanMailboxSaysZero()
    {
        StandInStore store = new(Bystander);
        Assert.Equal(new ContactsElsewhere(Bystander, 0), LiveOutlookTestMailer.ReadContactsOf(store, Hub, null));

        store.Contacts.Put("Ada Example");
        store.Contacts.Add("Suppliers", 2).Put("Example Ltd", company: "Example Ltd " + Tag + OtherRun);
        Assert.Equal(new ContactsElsewhere(Bystander, 1), LiveOutlookTestMailer.ReadContactsOf(store, Hub, null));

        List<string> output = new();
        Assert.Empty(Judge(output.Add, new ContactsElsewhere(Bystander, 0)));
        Assert.StartsWith("sweep[" + Bystander + "]: taggedArtifacts=0 ", Assert.Single(output), StringComparison.Ordinal);
    }

    [Fact]
    public void AnotherMailboxsFolderThatDoesNotRead_IsNotProven_NeverZero()
    {
        StandInStore store = new(Bystander);
        store.Calendar.TableFailures = 9;
        List<string> output = new();

        ContactsElsewhere reading = LiveOutlookTestMailer.ReadContactsOf(store, Hub, null)!;
        IReadOnlyList<string> refusals = Judge(output.Add, reading);

        Assert.NotNull(reading.NotRead);
        Assert.StartsWith("CONTACTS NOT PROVEN: '" + Bystander + "'", Assert.Single(refusals), StringComparison.Ordinal);
        Assert.DoesNotContain(output, line => line.Contains("taggedArtifacts=0", StringComparison.Ordinal));
    }

    [Fact]
    public void TheHub_ItsMailboxUnderAnotherEntry_AndPublicFolders_AreNotLookedIn_AndTheLastTwoAreSaid()
    {
        Assert.Null(LiveOutlookTestMailer.ReadContactsOf(new StandInStore(Hub), Hub, null));

        StandInStore again = new(Bystander);
        again.PropertyAccessor.All["http://schemas.microsoft.com/mapi/proptag/0x0FFA0102"] = new byte[] { 0xAB, 0xCD };
        again.Contacts.Put("Ada Example " + Tag + Marker);
        ContactsElsewhere sameMailbox = LiveOutlookTestMailer.ReadContactsOf(again, Hub, "ABCD")!;
        ContactsElsewhere publicFolders = LiveOutlookTestMailer.ReadContactsOf(new StandInStore("Public Folders") { ExchangeStoreType = 2 }, Hub, "ABCD")!;
        Assert.NotNull(sameMailbox.PassedOver);
        Assert.NotNull(publicFolders.PassedOver);
        Assert.Equal(1, LiveOutlookTestMailer.ReadContactsOf(again, Hub, "FFFF")!.Tagged);

        List<string> output = new();
        Assert.Empty(Judge(output.Add, sameMailbox, publicFolders));
        Assert.All(output, line => Assert.Contains("not looked in", line, StringComparison.Ordinal));
        Assert.Equal(2, output.Count);
    }
}
