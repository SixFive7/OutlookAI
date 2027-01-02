// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The clean-up of test folders, over a made-up mailbox (<see cref="LiveOutlookTestMailer.RemoveTestFoldersOnce"/>). A delete
/// of a folder takes all that is in it, so a test folder goes only when everything in it is a recorded run's: each item by the
/// tag and a recorded marker, and each folder by its name.
/// </summary>
public sealed class TestFolderRemovalTests
{
    private const string TestFolder = LiveOutlookTestMailer.TestFolderNamePrefix + "-Moved";
    private const string Tag = LiveOutlookTestMailer.SubjectTag;

    private readonly StandInStore _store = new("hub@example.test");
    private readonly List<string> _stayed = new();

    private static string OfThisRun => Tag + " " + LiveRunMarker.Current + " seed";

    /// <summary>As many passes as the clean-up makes. Gives what stayed after the last.</summary>
    private string? CleanUp()
    {
        for (int pass = 0; pass < 6; pass++)
        {
            _stayed.Clear();
            LiveOutlookTestMailer.RemoveTestFoldersOnce(_store.Session, _store, _stayed);
        }

        return _stayed.Count == 0 ? null : string.Join("; ", _stayed);
    }

    private IEnumerable<string> Folders()
    {
        static IEnumerable<string> Below(StandInFolder folder) => folder.Folders.All.SelectMany(f => Below(f).Prepend(f.Name));
        return Below(_store.Root).Where(name => name.Contains(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal));
    }

    [Fact]
    public void ATestFolder_WithOnlyThisRunsItems_GoesForGood_TheFoldersInItToo()
    {
        StandInFolder folder = _store.Inbox.Add(TestFolder, 0);
        StandInItem item = folder.Put(OfThisRun, "IPM.Note");
        StandInItem below = folder.Add(TestFolder + "-Below", 0).Put(OfThisRun, "IPM.Note");

        Assert.Null(CleanUp());

        Assert.Empty(Folders());

        // To Deleted Items, where the sweep of the items comes last.
        Assert.Equal(new[] { item, below }.ToHashSet(), _store.DeletedItems.Held.ToHashSet());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFolderThatIsNoTestFolder_KeepsTheTestFolderItStandsIn(bool inDeletedItems)
    {
        // Somebody filed a folder of theirs in it, with a mail in it that no test made.
        StandInFolder folder = (inDeletedItems ? _store.DeletedItems : _store.Inbox).Add(TestFolder, 0);
        StandInItem theirs = folder.Add("Projects", 0).Put("Lunch", "IPM.Note");

        Assert.Equal("0 item(s) that no recorded run made and 1 folder(s) that are no test folder", CleanUp());

        Assert.Same(folder, theirs.Folder!.Parent);
        Assert.Equal(new[] { TestFolder }, Folders());
    }

    [Theory]
    [InlineData("Lunch")]
    [InlineData(Tag + " a mail about the tests")]
    [InlineData(Tag + " oair20260101000000 of a run nobody recorded")]
    [InlineData(null)]
    public void AnItemThatNoRecordedRunMade_KeepsTheFolder_AndTheRunsOwnItemsInIt(string? subject)
    {
        StandInFolder folder = _store.Inbox.Add(TestFolder, 0);
        StandInItem theirs = folder.Put(subject, "IPM.Note");
        StandInItem own = folder.Put(OfThisRun, "IPM.Note");

        Assert.Equal("1 item(s) that no recorded run made and 0 folder(s) that are no test folder", CleanUp());

        Assert.Equal(new[] { theirs, own }, folder.Held);
        Assert.Equal(0, own.Moves);
    }

    [Fact]
    public void AFolderThatDoesNotRead_Stays_AndTheOthersGo()
    {
        StandInFolder unread = _store.Inbox.Add(TestFolder, 0);
        unread.Put(OfThisRun, "IPM.Note");
        unread.FoldersFail = true;
        _store.Inbox.Add(TestFolder + "-2", 0);

        CleanUp();

        unread.FoldersFail = false;
        Assert.Equal(new[] { TestFolder }, Folders());
        Assert.Single(unread.Held);
    }

    [Fact]
    public void TheLastStep_TakesNoFolderThatHoldsAnything()
    {
        StandInFolder folder = _store.Inbox.Add(TestFolder, 0);
        folder.Put("came in since the look", "IPM.Note");
        Assert.Equal(0, LiveOutlookTestMailer.RemoveEmptyTestFolder(_store, folder, folder.EntryID));

        folder.Held.Clear();
        folder.Add("Projects", 0);
        Assert.Equal(0, LiveOutlookTestMailer.RemoveEmptyTestFolder(_store, folder, folder.EntryID));
        Assert.Same(_store.Inbox, folder.Parent);

        folder.Folders.All.Clear();
        Assert.Equal(1, LiveOutlookTestMailer.RemoveEmptyTestFolder(_store, folder, folder.EntryID));
        Assert.Same(_store.DeletedItems, folder.Parent);
    }
}
