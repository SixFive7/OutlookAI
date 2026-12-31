// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The contact writes on the Exchange VM's test account, in the test process (<see cref="LiveGuardedOutlookSession"/>)
/// and over stdio (<see cref="StdioHubOnlyGate"/>): this run's own contacts in the hub and nothing else.
/// </summary>
public sealed class ContactWriteSafetyTests
{
    private const string Hub = "test-account@example.invalid";
    private const string RealMailbox = "real-mailbox@example.invalid";
    private const string Marker = "oair20261228090000";
    private const string Suffix = LiveOutlookTestMailer.SubjectTag + Marker;
    private const string OtherRun = LiveOutlookTestMailer.SubjectTag + "oair20261227090000";
    private const string ContactId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF01";
    private static readonly LiveRunItemCheck Check = new(Hub, Marker, new RecipientAllowlist(new[] { Hub }));

    private static readonly string InHub = TestFolders.FolderEntryId(Hub, "Contacts/Test folder");
    private static readonly string Elsewhere = TestFolders.FolderEntryId(RealMailbox, "Contacts");
    private static readonly string InHubId = TestFolders.FolderId(Hub, "Contacts/Test folder");
    private static readonly string ElsewhereId = TestFolders.FolderId(RealMailbox, "Contacts");

    private static Dictionary<string, string> Fields(params string[] namesAndValues)
    {
        Dictionary<string, string> fields = new(StringComparer.Ordinal);
        for (int i = 0; i < namesAndValues.Length; i += 2)
        {
            fields[namesAndValues[i]] = namesAndValues[i + 1];
        }

        return fields;
    }

    private static readonly Dictionary<string, string> Own = Fields("FullName", "Ada Example " + Suffix, "Suffix", Suffix);

    // ------------------------------------------------------------------ the rule

    [Theory]
    [InlineData("FullName")]
    [InlineData("Suffix")]
    [InlineData("CompanyName")]
    [InlineData("DLName")]
    [InlineData("Body")]
    [InlineData("companyname")]
    public void ThisRunsContactInTheHub_IsAllowed_WhicheverTextCarriesTheTagAndTheMarker(string field)
    {
        Assert.Null(Check.RefusalForContact(Hub, LiveRunItemCheck.ContactValues(Fields(field, "Example " + Suffix), Array.Empty<string>()), "x"));
    }

    [Theory]
    [InlineData(RealMailbox, "Ada Example " + Suffix)]
    [InlineData(null, "Ada Example " + Suffix)]
    [InlineData(Hub, "Ada Example")]
    [InlineData(Hub, "Ada Example " + OtherRun)]
    [InlineData(Hub, "Ada Example " + Marker)]
    public void AContactOutsideTheHub_WithoutTheTag_OrOfAnotherRun_IsRefused(string? store, string name)
    {
        string? refusal = Check.RefusalForContact(store, Fields("FullName", name), "x");

        Assert.StartsWith(LiveRunItemCheck.Refused, refusal!, StringComparison.Ordinal);
        Assert.DoesNotContain("Ada", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void TheTagAndTheMarker_MustStandTogether_InTheFirstLineOfTheNotes()
    {
        Assert.NotNull(Check.RefusalForContact(Hub, Fields("FullName", "Ada " + LiveOutlookTestMailer.SubjectTag, "CompanyName", Marker), "x"));
        Assert.NotNull(Check.RefusalForContact(Hub, Fields("Body", "notes\r\n" + Suffix), "x"));
        Assert.NotNull(Check.RefusalForContact(Hub, Fields("JobTitle", Suffix), "x"));
    }

    [Theory]
    [InlineData("Birthday")]
    [InlineData("Anniversary")]
    public void ABirthdayOrAnAnniversary_IsRefused_AlsoWhenOutlookDidNotGiveIt(string day)
    {
        Dictionary<string, string> with = Fields("FullName", "Ada Example " + Suffix, day, "1990-04-01");
        Assert.Contains("birthday or an anniversary", Check.RefusalForContact(Hub, with, "x")!, StringComparison.Ordinal);
        Assert.NotNull(Check.RefusalForContact(Hub, LiveRunItemCheck.ContactValues(Own, new[] { day }), "x"));
        Assert.Null(Check.RefusalForContact(Hub, Fields("FullName", "Ada Example " + Suffix, day, string.Empty), "x"));
    }

    [Fact]
    public void AfterAChangeOfTheName_ThePartThatWasNotSet_IsNoLongerCountedOn()
    {
        Assert.NotNull(Check.RefusalForContact(Hub, LiveRunItemCheck.AfterChange(Own, Fields("FullName", "Ada Example")), "x"));
        Assert.NotNull(Check.RefusalForContact(Hub, LiveRunItemCheck.AfterChange(Own, Fields("Suffix", string.Empty)), "x"));
        Assert.Null(Check.RefusalForContact(Hub, LiveRunItemCheck.AfterChange(Own, Fields("LastName", "Sample")), "x"));
        Assert.Null(Check.RefusalForContact(Hub, LiveRunItemCheck.AfterChange(Own, Fields("JobTitle", "Engineer")), "x"));
    }

    // ------------------------------------------------------------------ in the test process

    /// <summary>A guarded session over one contact, and the writes that reached the session beneath it.</summary>
    private static LiveGuardedOutlookSession Session(List<string> written, ComContact? contact, string? error = "ItemNotFound")
    {
        IOutlookSession inner = StandInSession.Create(Array.Empty<ComStoreDetail>(), script: s =>
        {
            s.Answering(nameof(IOutlookSession.TryReadContact), args =>
            {
                args![2] = contact == null ? error : null;
                return contact;
            });
            foreach (string write in new[]
            {
                nameof(IOutlookSession.TryCopyContact), nameof(IOutlookSession.TryCreateContact), nameof(IOutlookSession.TryChangeContact),
                nameof(IOutlookSession.TryMoveContact), nameof(IOutlookSession.TryRestoreContact),
            })
            {
                s.Answering(write, _ =>
                {
                    written.Add(write);
                    return null;
                });
            }
        });
        return new LiveGuardedOutlookSession(inner, Check);
    }

    private static ComContact Contact(string store, Dictionary<string, string> values, params string[] unread)
    {
        ComContactFolder folder = new(TestFolders.FolderEntryId(store, "Contacts"), "Contacts", null, store, false, false, 1);
        return new ComContact(ContactId, folder, false, null, values, null, Array.Empty<ComAttachmentInfo>(), null, unread);
    }

    private static void Refused(List<string> written, Action write)
    {
        Assert.StartsWith(LiveRunItemCheck.Refused, Assert.Throws<InvalidOperationException>(write).Message, StringComparison.Ordinal);
        Assert.Empty(written);
    }

    [Fact]
    public void ACreate_IsAllowedInTheHubAlone_WithTheTagAndTheMarker_AndNoBirthday()
    {
        List<string> written = new();
        LiveGuardedOutlookSession session = Session(written, null);

        Refused(written, () => session.TryCreateContact(Elsewhere, Own, out _, out _));
        Refused(written, () => session.TryCreateContact("00", Own, out _, out _));
        Refused(written, () => session.TryCreateContact(InHub, Fields("FullName", "Ada Example"), out _, out _));
        Refused(written, () => session.TryCreateContact(InHub, Fields("FullName", "Ada Example " + OtherRun), out _, out _));
        Refused(written, () => session.TryCreateContact(InHub, Fields("FullName", "Ada Example " + Suffix, "Birthday", "1990-04-01"), out _, out _));

        session.TryCreateContact(InHub, Own, out _, out _);
        Assert.Equal(new[] { nameof(IOutlookSession.TryCreateContact) }, written);
    }

    public static TheoryData<string, string, string?, string?> NotThisRuns => new()
    {
        { RealMailbox, "Ada Example " + Suffix, null, null },
        { Hub, "Ada Example " + OtherRun, null, null },
        { Hub, "Ada Example", null, null },
        { Hub, "Ada Example " + Suffix, "1990-04-01", null },
        { Hub, "Ada Example " + Suffix, null, "Anniversary" },
    };

    [Theory]
    [MemberData(nameof(NotThisRuns))]
    public void AContactThatIsNotThisRuns_IsNotCopiedChangedOrMoved(string store, string name, string? birthday, string? unread)
    {
        List<string> written = new();
        Dictionary<string, string> values = Fields("FullName", name);
        if (birthday != null)
        {
            values["Birthday"] = birthday;
        }

        LiveGuardedOutlookSession session = Session(written, Contact(store, values, unread == null ? Array.Empty<string>() : new[] { unread }));

        Refused(written, () => session.TryCopyContact(ContactId, null, "made-up folder", "1", out _));
        Refused(written, () => session.TryChangeContact(ContactId, null, null, Fields("JobTitle", "Engineer"), out _));
        Refused(written, () => session.TryMoveContact(ContactId, null, null, null, out _, out _));
        Refused(written, () => session.TryMoveContact(ContactId, null, null, InHub, out _, out _));
    }

    [Fact]
    public void ThisRunsOwnContact_IsCopiedChangedMovedAndDeleted_AndMovedNowhereOutsideTheHub()
    {
        List<string> written = new();
        LiveGuardedOutlookSession session = Session(written, Contact(Hub, Own));

        Refused(written, () => session.TryMoveContact(ContactId, null, null, Elsewhere, out _, out _));
        Refused(written, () => session.TryChangeContact(ContactId, null, null, Fields("Birthday", "1990-04-01"), out _));
        Refused(written, () => session.TryChangeContact(ContactId, null, null, Fields("FullName", "Ada Example"), out _));

        session.TryCopyContact(ContactId, null, "made-up folder", "1", out _);
        session.TryChangeContact(ContactId, null, null, Fields("JobTitle", "Engineer"), out _);
        session.TryMoveContact(ContactId, null, null, InHub, out _, out _);
        session.TryMoveContact(ContactId, null, null, null, out _, out _);
        Assert.Equal(
            new[]
            {
                nameof(IOutlookSession.TryCopyContact), nameof(IOutlookSession.TryChangeContact),
                nameof(IOutlookSession.TryMoveContact), nameof(IOutlookSession.TryMoveContact),
            },
            written);
    }

    [Fact]
    public void AContactThatDoesNotRead_IsRefused_AndOneThatIsNotThere_IsTheProductsToAnswer()
    {
        List<string> written = new();
        Refused(written, () => Session(written, null, "NotAContact").TryMoveContact(ContactId, null, null, null, out _, out _));

        Session(written, null).TryMoveContact(ContactId, null, null, null, out _, out _);
        Assert.Single(written);
    }

    [Fact]
    public void ARestore_GoesIntoTheHubAlone()
    {
        List<string> written = new();
        LiveGuardedOutlookSession session = Session(written, null);

        Refused(written, () => session.TryRestoreContact("made-up.msg", Elsewhere, out _, out _));
        session.TryRestoreContact("made-up.msg", InHub, out _, out _);
        Assert.Single(written);
    }

    // ------------------------------------------------------------------ over stdio

    private static JsonElement Args(object arguments) => JsonSerializer.SerializeToElement(arguments);

    private static string? StoreOf(string folderEntryIdHex)
    {
        object?[] args = { folderEntryIdHex, null };
        return TestFolders.Describe(args)?.StoreDisplayName;
    }

    private static StdioHubOnlyGate Gate() => new(Check, (_, _, _) => "never asked", StoreOf);

    private static string? Change(StdioHubOnlyGate gate, params object[] changes) => gate.RefusalFor("change_contacts", Args(new { changes }));

    private static void Read(StdioHubOnlyGate gate, string id, string store, Dictionary<string, string> fields, params string[] notRead)
    {
        gate.Observe(Args(new { contacts = new object[] { new { id, store, fields, notRead } } }));
    }

    [Fact]
    public void TheToolsThatOnlyRead_GoThrough()
    {
        StdioHubOnlyGate gate = Gate();
        Assert.Null(gate.RefusalFor("list_contacts", Args(new { })));
        Assert.Null(gate.RefusalFor("read_contacts", Args(new { ids = new[] { "c1" } })));
        Assert.Null(gate.RefusalFor("undo_contact_changes", Args(new { })));
    }

    [Fact]
    public void ANewContact_GoesIntoTheHubAlone_WithTheTagAndTheMarker_AndNoBirthday()
    {
        StdioHubOnlyGate gate = Gate();

        Assert.Null(Change(gate, new { action = "create", folder_id = InHubId, fields = Own }));
        Assert.Contains("only in the hub", Change(gate, new { action = "create", folder_id = ElsewhereId, fields = Own })!, StringComparison.Ordinal);
        Assert.NotNull(Change(gate, new { action = "create", fields = Own }));
        Assert.NotNull(Change(gate, new { action = "create", folder_id = "made up", fields = Own }));
        Assert.NotNull(Change(gate, new { action = "create", folder_id = InHubId }));
        Assert.NotNull(Change(gate, new { action = "create", folder_id = InHubId, fields = Fields("FullName", "Ada Example " + OtherRun) }));
        Assert.NotNull(Change(gate, new { action = "create", folder_id = InHubId, fields = Fields("FullName", "Ada Example " + Suffix, "Birthday", "1990-04-01") }));
    }

    [Fact]
    public void AContactThisClientDidNotRead_IsRefused_AListedOneToo()
    {
        StdioHubOnlyGate gate = Gate();
        Assert.Contains("has not read", Change(gate, new { action = "delete", id = "c1" })!, StringComparison.Ordinal);

        gate.Observe(Args(new { folders = new object[] { new { store = Hub, contacts = new object[] { new { id = "c1", fields = Own } } } } }));
        Assert.Contains("has not read", Change(gate, new { action = "delete", id = "c1" })!, StringComparison.Ordinal);
        Assert.NotNull(Change(gate, new { action = "delete" }));
    }

    [Fact]
    public void AContactThatIsNotThisRuns_IsRefused_WhateverTheAction()
    {
        StdioHubOnlyGate gate = Gate();
        Read(gate, "elsewhere", RealMailbox, Own);
        Read(gate, "other-run", Hub, Fields("FullName", "Ada Example " + OtherRun));
        Read(gate, "person", Hub, Fields("FullName", "Ada Example"));
        Read(gate, "birthday", Hub, Fields("FullName", "Ada Example " + Suffix, "Birthday", "1990-04-01"));
        Read(gate, "not-whole", Hub, Own, "Birthday");

        foreach (string id in new[] { "elsewhere", "other-run", "person", "birthday", "not-whole" })
        {
            Assert.NotNull(Change(gate, new { action = "change", id, fields = Fields("JobTitle", "Engineer") }));
            Assert.NotNull(Change(gate, new { action = "move", id, folder_id = InHubId }));
            Assert.NotNull(Change(gate, new { action = "delete", id }));
        }
    }

    [Fact]
    public void ThisRunsOwnContact_GoesThrough_AndIsReadAgainBeforeTheNextChange()
    {
        StdioHubOnlyGate gate = Gate();
        Read(gate, "c1", Hub, Own);

        Assert.NotNull(Change(gate, new { action = "move", id = "c1", folder_id = ElsewhereId }));
        Assert.NotNull(Change(gate, new { action = "change", id = "c1", fields = Fields("Suffix", string.Empty) }));
        Assert.NotNull(Change(gate, new { action = "replace", id = "c1" }));
        Assert.Null(Change(gate, new { action = "change", id = "c1", fields = Fields("JobTitle", "Engineer") }));
        Assert.Contains("has not read", Change(gate, new { action = "delete", id = "c1" })!, StringComparison.Ordinal);

        Read(gate, "c1", Hub, Own);
        Assert.Null(Change(gate, new { action = "delete", id = "c1" }));
    }

    [Fact]
    public void OneEntryThatIsNotThisRuns_RefusesTheWholeCall_AndACallWithoutAListToo()
    {
        StdioHubOnlyGate gate = Gate();
        Read(gate, "c1", Hub, Own);

        Assert.NotNull(Change(gate, new { action = "delete", id = "c1" }, new { action = "delete", id = "c2" }));
        Assert.Null(Change(gate, new { action = "delete", id = "c1" }));
        Assert.NotNull(gate.RefusalFor("change_contacts", Args(new { })));
        Assert.NotNull(gate.RefusalFor("change_contacts", Args(new { changes = "all" })));
    }

    [Fact]
    public void AnUndo_TakesARunThisClientWasGiven_AndEndsWhatWasReadBefore()
    {
        StdioHubOnlyGate gate = Gate();
        gate.Observe(Args(new { runs = new object[] { new { run = "listed" } } }));
        gate.Observe(Args(new { run = "given", entries = Array.Empty<object>() }));
        Read(gate, "c1", Hub, Own);

        Assert.NotNull(gate.RefusalFor("undo_contact_changes", Args(new { run = "listed" })));
        Assert.NotNull(gate.RefusalFor("undo_contact_changes", Args(new { run = "made up" })));
        Assert.Null(gate.RefusalFor("undo_contact_changes", Args(new { run = "given" })));
        Assert.Contains("has not read", Change(gate, new { action = "delete", id = "c1" })!, StringComparison.Ordinal);
    }
}
