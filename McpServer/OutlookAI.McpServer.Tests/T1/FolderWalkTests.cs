// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one walk over Outlook's folders (<see cref="FolderWalk"/>) and what is made of it: list_folders' tree, the count of a
/// search, and the names of a shared mailbox's folders. A folder that does not open is named in each of them.
/// </summary>
public sealed class FolderWalkTests
{
    private const int LogonFailed = unchecked((int)0x80040111);

    /// <summary>A folder as the walk asks Outlook for it. Public, because the walk binds late.</summary>
    public sealed class Folder
    {
        private readonly Folder[] _below;

        /// <summary>Creates a folder with these below it.</summary>
        public Folder(string name, params Folder[] below)
        {
            Name = name;
            _below = below;
        }

        /// <summary>Its name.</summary>
        public string Name { get; }

        /// <summary>What Outlook answers when it is opened.</summary>
        public Exception? Opening { get; init; }

        /// <summary>What Outlook answers when its properties are asked for.</summary>
        public Exception? Asking { get; init; }

        /// <summary>What Outlook answers when the folders in it are asked for.</summary>
        public Exception? Listing { get; init; }

        /// <summary>Whether it holds itself, so that there is no end below it.</summary>
        public bool HoldsItself { get; init; }

        /// <summary>The folders in it.</summary>
        public Folders Folders => Listing != null ? throw Listing : new Folders(HoldsItself ? new[] { this } : _below);

        /// <summary>Its properties are asked of the folder itself.</summary>
        public Folder PropertyAccessor => this;

        /// <summary>Name, count, whether it has folders, id, container class, whether it is hidden, and its type.</summary>
        public object[] GetProperties(object[] names)
        {
            return Asking != null ? throw Asking : new object[] { Name, 3, HoldsItself || _below.Length > 0, "0" + Name, "IPF.Note", false, 1 };
        }

        /// <summary>How many of its mails are unread.</summary>
        public object GetProperty(string name) => 1;
    }

    /// <summary>Outlook's Folders, counted from 1.</summary>
    public sealed class Folders
    {
        private readonly Folder[] _folders;

        /// <summary>Creates the list.</summary>
        public Folders(Folder[] folders) => _folders = folders;

        /// <summary>How many.</summary>
        public int Count => _folders.Length;

        /// <summary>One of them.</summary>
        public Folder this[int position] => _folders[position - 1].Opening is Exception failure ? throw failure : _folders[position - 1];
    }

    private static COMException Refused() => new("not now", LogonFailed);

    private static (List<ComFolderInfo> Folders, List<ComNotRead> NotRead, bool CapReached) List(Folder top, int cap = 100)
    {
        List<ComFolderInfo> folders = new();
        List<ComNotRead> notRead = new();
        return (folders, notRead, OutlookComSession.ListFrom(top, "Mail", cap, folders, notRead));
    }

    private static ComFolderCounts Count(Folder top) => OutlookComSession.CountFrom(top, null, true, 100, untilMail: false, timeBudgetMs: 0);

    [Fact]
    public void AFolderThatDoesNotOpen_IsNamed_AndTheWalkGoesOn()
    {
        Folder top = new(
            "top",
            new Folder("Projects", new Folder("2025"), new Folder("2026") { Opening = Refused() }, new Folder("2027")),
            new Folder("Locked", new Folder("Below")) { Listing = Refused() },
            new Folder("Old") { Asking = new UnauthorizedAccessException() },
            new Folder("Inbox"));

        (List<ComFolderInfo> folders, List<ComNotRead> notRead, bool capReached) = List(top);
        Assert.Equal(new[] { "Inbox", "Locked", "Projects", "Projects/2025", "Projects/2027" }, folders.Select(f => f.Path));
        Assert.All(folders, f => Assert.Equal(("Mail", 3L, 1L, "0" + f.Name), (f.StoreDisplayName, f.ItemCount!.Value, f.UnreadCount!.Value, f.EntryId)));
        Assert.Equal(
            new (string?, string?, string)[]
            {
                ("Mail", "Locked", "Outlook does not list the folders in it (COMException 0x80040111)"),
                ("Mail", null, "Outlook does not open a folder in it (UnauthorizedAccessException)"),
                ("Mail", "Projects", "Outlook does not open a folder in it (COMException 0x80040111)"),
            },
            notRead.Select(n => (n.StoreDisplayName, n.FolderPath, n.Reason)));
        Assert.False(capReached);

        ComFolderCounts counted = Count(top);
        Assert.Equal(new[] { "Projects", "Projects/2025", "Projects/2027", "Locked", "Inbox" }, counted.Folders.Select(f => f.Path));
        Assert.Equal((false, 3), (counted.AllRead, counted.NotRead.Count));

        ComFolderPathList names = OutlookComSession.PathsFrom(top, 100);
        Assert.Equal((true, 5), (names.Incomplete, names.Segments.Count));
        Assert.Equal(new[] { "Projects", "2025" }, names.Segments[1]);
        Assert.False(OutlookComSession.PathsFrom(new Folder("top", new Folder("Inbox")), 100).Incomplete);
    }

    [Theory]
    [InlineData(unchecked((int)0x80010108))]
    [InlineData(unchecked((int)0x800706BA))]
    [InlineData(null)]
    public void AnOutlookThatGoesAway_IsAnError_AndNotATreeWithLessInIt(int? hresult)
    {
        // The dynamic binder says it in its own way when the question for a name does not get through.
        Exception gone = hresult is int code ? new COMException("gone", code) : new MissingMemberException("Could not get dispatch ID for Name (error: 0x800706BA).");
        foreach (Folder below in new[] { new Folder("B") { Opening = gone }, new Folder("B") { Asking = gone }, new Folder("B", new Folder("C")) { Listing = gone } })
        {
            Folder top = new("top", new Folder("A"), new Folder("Projects", below));
            Assert.Same(gone, Record.Exception(() => List(top)));
            Assert.Same(gone, Record.Exception(() => Count(top)));
            Assert.Same(gone, Record.Exception(() => OutlookComSession.PathsFrom(top, 100)));
        }
    }

    [Fact]
    public void ATreeWithoutAnEnd_IsWalkedToItsBound_AndNamedThere()
    {
        // Without the bound the walk would overflow the stack, which nothing can catch.
        (List<ComFolderInfo> folders, List<ComNotRead> notRead, _) = List(new Folder("top", new Folder("Loop") { HoldsItself = true }));
        Assert.Equal(OutlookComSession.FolderWalkDepthGuard, folders.Count);
        ComNotRead named = Assert.Single(notRead);
        Assert.Equal((folders[^1].Path, "its folders are nested too deep to read"), (named.FolderPath, named.Reason));
    }

    [Fact]
    public void TheListing_IsByName_AndTwoFoldersOfOneNameByTheirPlace_AndEndsAtItsBound()
    {
        Folder top = new("top", new Folder("Zebra"), new Folder("archive", new Folder("first")), new Folder("Archive", new Folder("second")));
        Assert.Equal(new[] { "archive", "archive/first", "Archive", "Archive/second", "Zebra" }, List(top).Folders.Select(f => f.Path));

        (List<ComFolderInfo> folders, _, bool capReached) = List(top, cap: 4);
        Assert.Equal((4, true), (folders.Count, capReached));
        Assert.False(List(top, cap: 5).CapReached);
    }

    [Fact]
    public void TheSweepOfOneFolder_IsBoundByTheFoldersItOpens_WhateverTheyAre()
    {
        // 500 folders below the one that was asked for. All of them open, or every second one does not: each costs its calls.
        foreach (Exception? opening in new[] { null, Refused() })
        {
            Folder[] below = Enumerable.Range(0, 500).Select(i => new Folder("F" + i) { Opening = i % 2 == 1 ? opening : null }).ToArray();
            int visited = 0;
            FolderWalk walk = new(
                _ =>
                {
                    visited++;
                    return true;
                },
                OutlookComSession.ScopedSweepBound(new OutlookComSession.SweepTally(0)));
            walk.From(new Folder("asked for", below));

            Assert.Equal(OutlookComSession.MaxScopedSweepFolders, visited + walk.NotRead.Count);
            Assert.Equal(500 + 1 - OutlookComSession.MaxScopedSweepFolders, walk.LeftOut);
        }

        OutlookComSession.SweepTally late = new(1);
        Thread.Sleep(20);
        FolderWalk ended = new(_ => true, OutlookComSession.ScopedSweepBound(late));
        ended.From(new Folder("asked for", new Folder("1"), new Folder("2")));
        Assert.Equal(2, ended.LeftOut);
    }

    [Fact]
    public void ARefusal_IsNoOutlookThatWentAway_AndNoFaultOfOurs()
    {
        Assert.True(ComObjects.IsRefusal(Refused()));
        Assert.True(ComObjects.IsRefusal(new UnauthorizedAccessException()));
        Assert.True(ComObjects.IsRefusal(new Microsoft.CSharp.RuntimeBinder.RuntimeBinderException()));
        Assert.False(ComObjects.IsRefusal(new COMException("gone", unchecked((int)0x80010108))));
        Assert.False(ComObjects.IsRefusal(new InvalidComObjectException()));
        Assert.False(ComObjects.IsRefusal(new MissingMemberException()));
        Assert.False(ComObjects.IsRefusal(new NullReferenceException()));
    }

    [Theory]
    [InlineData(0x80010001)]
    [InlineData(0x8001010A)]
    public void AValueABusyOutlookDidNotLookAt_IsAnError_AndNoMailWithoutIt(uint busy)
    {
        COMException raised = new("busy", unchecked((int)busy));
        Assert.Same(raised, Assert.Throws<COMException>(() => ComObjects.TryGetString(() => throw raised)));
        Assert.Same(raised, Assert.Throws<COMException>(() => ComObjects.TryGetValue<int>(() => throw raised)));
        Assert.Null(ComObjects.TryGetString(() => throw Refused()));
    }

    [Fact]
    public void ASharedMailboxesHit_IsLookedForAgain_UntilAllFoldersWereRead()
    {
        // The index files a mail in Archive/2024 of a shared mailbox under 2024 alone.
        ComFolderPathList without = new(new[] { new[] { "Inbox" } }, incomplete: true);
        ComFolderPathList all = new(new[] { new[] { "Inbox" }, new[] { "Archive", "2024" } });

        Assert.Equal(("AA01", null, 2), Locate(without, all));
        Assert.Equal((null, "url:FoldersNotAllRead fallback:NoItemPathDisplay", 3), Locate(without, without, without));
        Assert.Equal((null, "url:FolderNotFound fallback:NoItemPathDisplay", 1), Locate(new ComFolderPathList(new[] { new[] { "Inbox" } })));
    }

    [Fact]
    public void ASharedMailboxesHitThatIsNoLongerInItsFolder_IsNotSaidToHaveNoFolder()
    {
        // The path names the account the shared mailbox is opened with, so the folder it leads to is not there.
        ComFolderPathList all = new(new[] { new[] { "Archive", "2024" } });
        (_, string? error, _) = Locate("/alice@example.com/Shared Mailbox/2024/Offer", "NoSubjectTimeMatch", all);
        Assert.Equal("url:NoSubjectTimeMatch fallback:FolderNotFound", error);
        Assert.Contains("Search again for a fresh id", LocateFailureAdvice.Describe(error), StringComparison.Ordinal);
    }

    private static (string? EntryId, string? Error, int Walks) Locate(params ComFolderPathList[] trees) => Locate(null, null, trees);

    /// <param name="itemPath">What the index says of where the mail is.</param>
    /// <param name="noMail">Why the folder that is there gives no mail; null when it gives one.</param>
    /// <param name="trees">What each reading of the mailbox's folders gives.</param>
    private static (string? EntryId, string? Error, int Walks) Locate(string? itemPath, string? noMail, params ComFolderPathList[] trees)
    {
        int walks = 0;
        IOutlookSession session = ForwardingSession.Create((method, args) =>
        {
            if (method.Name == nameof(IOutlookSession.ListFolderPaths))
            {
                return trees[walks++];
            }

            IReadOnlyList<string> path = (IReadOnlyList<string>)args![2]!;
            bool there = path.Count > 1 && path[0] == "Archive";
            args[4] = there ? noMail : "FolderNotFound";
            return there && noMail == null ? new[] { new ComMailCandidate("AA01", null, new ComMailMarks("Offer", null, null, null, null)) } : Array.Empty<ComMailCandidate>();
        });
        HitLocationResult located = HitLocator.Locate(session, new IndexHit
        {
            ItemPathDisplay = itemPath,
            StorePrefix = AliceMailbox.StorePrefix,
            StoreDisplayName = AliceMailbox.Store,
            StoreType = 1,
            FolderSegments = new[] { "Shared Mailbox", "2024" },
            Subject = "Offer",
        });
        return (located.EntryId, located.Error, walks);
    }
}
