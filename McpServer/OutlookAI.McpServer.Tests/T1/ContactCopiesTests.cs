// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Reflection;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The runs of changes on the disk: their names, their journal, and how long they stay.</summary>
public sealed class ContactCopiesTests
{
    private DateTime _now = new(2030, 3, 1, 12, 0, 0, DateTimeKind.Utc);

    private readonly ContactCopies _copies;

    public ContactCopiesTests()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - these tests would write in the real folder");
        _copies = new ContactCopies(() => _now);
    }

    [Fact]
    public void ARunIsNamedAfterItsMoment_AndKeptFor90Days()
    {
        string run = _copies.Start(undoes: null);
        Assert.Matches("^20300301T120000Z-[0-9a-f]{4}$", run);
        Assert.Equal(_now, ContactCopies.StartOf(run));
        Assert.Equal("2030-05-30", ContactCopies.KeptUntil(_now));
        File.WriteAllText(Path.Combine(ContactCopyFolder.OfRun(run), "0001.msg"), "a copy");
        string[] others = { "20300301T120000Z", "20300301T120000Z-abcde", "20301301T120000Z-abcd", "notes" };
        foreach (string other in others)
        {
            Directory.CreateDirectory(Path.Combine(ContactCopyFolder.Root, other));
        }

        // The last day counts to its end, whatever time of the day the run was.
        _now = new DateTime(2030, 5, 30, 23, 59, 59, DateTimeKind.Utc);
        _copies.RemoveOld();
        Assert.NotNull(_copies.Read(run));

        _now = _now.AddSeconds(1);
        string next = _copies.Start(undoes: null);
        _copies.RemoveOld();
        Assert.Null(_copies.Read(run));
        Assert.False(Directory.Exists(ContactCopyFolder.OfRun(run)));
        Assert.NotNull(_copies.Read(next));

        // Whatever is not called like a run is not the clean-up's.
        Assert.All(others, other => Assert.True(Directory.Exists(Path.Combine(ContactCopyFolder.Root, other)), other));
        Assert.All(others, other => Assert.Null(ContactCopies.StartOf(other)));
    }

    [Fact]
    public void TheTool_SaysHowLongAChangeCanBeUndone()
    {
        string description = typeof(OutlookTools).GetMethod(nameof(OutlookTools.ChangeContacts))!
            .GetCustomAttribute<DescriptionAttribute>()!.Description;

        Assert.Contains("for " + ContactCopies.KeptDays + " days", description, StringComparison.Ordinal);
    }

    [Fact]
    public void ACopyThatIsInUse_DoesNotStopTheCleanUp_AndGoesANextTime()
    {
        string first = _copies.Start(undoes: null);
        string second = _copies.Start(undoes: null);
        string file = Path.Combine(ContactCopyFolder.OfRun(first), "0001.msg");
        File.WriteAllText(file, "a copy");
        _now = _now.AddDays(ContactCopies.KeptDays + 1);
        using (new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            _copies.RemoveOld();
            Assert.True(File.Exists(file));
            Assert.False(Directory.Exists(ContactCopyFolder.OfRun(second)));
        }

        _copies.RemoveOld();
        Assert.False(Directory.Exists(ContactCopyFolder.OfRun(first)));
    }

    [Fact]
    public void ARunPastItsLastDay_IsNotReadAnyMore_AlsoWhileItsFilesCannotBeRemoved()
    {
        string run = _copies.Start(undoes: null);
        using (new FileStream(Path.Combine(ContactCopyFolder.OfRun(run), "journal.jsonl"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            _now = _now.AddDays(ContactCopies.KeptDays);
            _copies.RemoveOld();
            Assert.NotNull(_copies.Read(run));

            _now = _now.AddDays(1);
            _copies.RemoveOld();
            Assert.True(Directory.Exists(ContactCopyFolder.OfRun(run)));
            Assert.Null(_copies.Read(run));
            Assert.DoesNotContain(_copies.ReadAll().Runs, r => r.Name == run);
        }

        _copies.RemoveOld();
        Assert.False(Directory.Exists(ContactCopyFolder.OfRun(run)));
    }

    [Fact]
    public void AJournal_SaysAfterwardsWhatWasInIt()
    {
        string run = _copies.Start(undoes: "20300101T000000Z-abcd");
        ContactRunEntry entry = new()
        {
            Entry = 3,
            Action = ContactActions.Change,
            Before = State("A1", "one\r\n\"two\" \\ \u00E9\u4E2D\uD83D\uDE00"),
            Asked = new Dictionary<string, string> { ["Body"] = string.Empty, ["Photo"] = @"C:\pictures\a.jpg" },
            Target = "Contacts/Suppliers",
            Copy = new ComContactCopy(@"C:\copies\0003.msg", null, @"C:\copies\0003.jpg"),
        };
        _copies.Append(run, ContactJournal.BeforeLine(entry));

        ContactRun read = _copies.Read(run)!;
        Assert.Equal("20300101T000000Z-abcd", read.Undoes);
        Assert.Equal(_now, read.StartedUtc);
        ContactRunEntry back = Assert.Single(read.Entries);
        Assert.Equal(MutationOutcome.Unknown, back.Outcome);
        Assert.Null(back.After);
        Assert.Equal((3, "change", "Contacts/Suppliers"), (back.Entry, back.Action, back.Target));
        Assert.Equal(entry.Asked, back.Asked);
        Assert.Equal((@"C:\copies\0003.msg", null, @"C:\copies\0003.jpg"), (back.Copy!.MessageFile, back.Copy.NotesFile, back.Copy.PhotoFile));
        Assert.True(back.Before!.IsLike(entry.Before));
        Assert.Equal(entry.Before.Facts, back.Before.Facts);
        Assert.Equal(new[] { "Spouse" }, back.Before.Unread);
        Assert.Equal((false, (int?)2048, "a hash"), (back.Before.InDeletedItems, back.Before.PhotoBytes, back.Before.FormattedNotes));

        entry.Outcome = MutationOutcome.Applied;
        entry.After = State("A2", "other");
        _copies.Append(run, ContactJournal.AfterLine(entry));
        back = Assert.Single(_copies.Read(run)!.Entries);
        Assert.Equal(MutationOutcome.Applied, back.Outcome);
        Assert.Equal("A2", back.After!.EntryId);
        Assert.False(back.After.IsLike(back.Before!));
        Assert.Equal(new[] { "Body" }, back.After.DifferencesFrom(back.Before!));
        Assert.Null(back.WrittenEntryId);

        entry.After = null;
        entry.WrittenEntryId = "A3";
        _copies.Append(run, ContactJournal.AfterLine(entry));
        back = Assert.Single(_copies.Read(run)!.Entries);
        Assert.Equal((null, "A3"), (back.After, back.WrittenEntryId));
    }

    /// <summary>A disk that is full, or a PC that loses its power, ends a line half-way.</summary>
    [Fact]
    public void ALineAfterOneThatWasCutOff_StandsOnALineOfItsOwn()
    {
        string run = _copies.Start(undoes: null);
        ContactRunEntry entry = new() { Entry = 1, Action = ContactActions.Create, Target = "Contacts" };
        _copies.Append(run, ContactJournal.BeforeLine(entry));
        string half = ContactJournal.BeforeLine(new ContactRunEntry { Entry = 2, Action = ContactActions.Create, Target = "Contacts" });
        File.AppendAllText(Path.Combine(ContactCopyFolder.OfRun(run), "journal.jsonl"), half[..(half.Length / 2)]);

        entry.Outcome = MutationOutcome.Applied;
        entry.After = State("A1", "notes");
        _copies.Append(run, ContactJournal.AfterLine(entry));

        ContactRunEntry back = Assert.Single(_copies.Read(run)!.Entries);
        Assert.Equal(MutationOutcome.Applied, back.Outcome);
        Assert.Equal("A1", back.After!.EntryId);
    }

    [Fact]
    public void APictureAndFormatting_AreComparedOnlyWhereTheEntrySetThem()
    {
        ContactState left = State("A1", "notes");
        ContactState other = State("A1", "notes");
        other.PhotoBytes = 300;
        other.FormattedNotes = null;
        bool AsLeft(params string[] asked) => other.IsAsLeft(left, asked.ToDictionary(name => name, _ => string.Empty));
        Assert.True(AsLeft("JobTitle"));
        Assert.False(AsLeft("Photo"));
        Assert.False(AsLeft("Body"));
        Assert.False(AsLeft("NotesFile"));
        Assert.True(State("A1", "notes").IsAsLeft(left, new Dictionary<string, string> { ["Photo"] = string.Empty, ["Body"] = string.Empty }));
    }

    /// <summary>Outlook has two ids for a folder of a shared mailbox and gives now the one and now the other.</summary>
    [Fact]
    public void AContactInAFolderWithTwoIds_IsStillWhereItWasLeft()
    {
        ContactState left = State("A1", "notes");
        ContactState now = State("A1", "notes");
        left.FolderEntryId = TestFolders.SharedFolderEntryId("Team", "Contacts", asOutlookGivesIt: true);
        now.FolderEntryId = TestFolders.SharedFolderEntryId("Team", "Contacts", asOutlookGivesIt: false);
        Assert.NotEqual(left.FolderEntryId, now.FolderEntryId);
        Assert.True(now.IsLike(left));
        now.FolderEntryId = TestFolders.SharedFolderEntryId("Team", "Contacts/Clients", asOutlookGivesIt: false);
        Assert.False(now.IsLike(left));
    }

    private static ContactState State(string entryId, string body)
    {
        return new ContactState
        {
            EntryId = entryId,
            StoreEntryId = "store",
            FolderEntryId = "folder",
            Folder = "Contacts",
            Store = "Work",
            HasPhoto = true,
            PhotoBytes = 2048,
            FormattedNotes = "a hash",
            Facts = new Dictionary<string, string> { ["Body"] = body, ["ownFields.Shoe size"] = "38" },
            Unread = new[] { "Spouse" },
        };
    }
}
