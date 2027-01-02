// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The index scope of a folder, for each kind of store and with and without its subfolders.
/// <para>
/// The index files another person's mailbox flat: a folder stands at <c>&lt;host&gt;/1/&lt;delegate&gt;/&lt;name&gt;</c>, without
/// the folders above it. A scope built from the whole path names a URL that does not exist, and the search then finds nothing
/// in any subfolder of that mailbox and gives no error.
/// </para>
/// <para>The URLs are made up, in the form Windows Search gives them.</para>
/// </summary>
public sealed class FolderScopeResolverTests
{
    private const string Sid = "{S-1-5-21-1111111111-2222222222-3333333333-1001}";
    private const string PrimaryPrefix = "mapi16://" + Sid + "/alice@example.com($deadbeef)";
    private const string DelegatePrefix = "mapi16://" + Sid + "/alice@example.com($deadbeef)/1/Sam Delegate";

    // ------------------------------------------------------- display-path derivation

    [Theory]
    // The user's own store: the folders above it stand in both the URL and the display path.
    [InlineData(PrimaryPrefix + "/0/Inbox", "/alice@example.com/Inbox")]
    [InlineData(PrimaryPrefix + "/0/Inbox/Fun/Immich", "/alice@example.com/Inbox/Fun/Immich")]
    [InlineData(PrimaryPrefix + "/0/Auto ongeluk", "/alice@example.com/Auto ongeluk")]
    // The store itself (no segment for its kind).
    [InlineData(PrimaryPrefix, "/alice@example.com")]
    // Another person's mailbox: the first name is the account it is opened through, never the mailbox's own display
    // name. A path that starts with the display name matches no row.
    [InlineData(DelegatePrefix, "/alice@example.com/Sam Delegate")]
    [InlineData(DelegatePrefix + "/20251015", "/alice@example.com/Sam Delegate/20251015")]
    // A slash at the end is allowed.
    [InlineData(PrimaryPrefix + "/0/Inbox/", "/alice@example.com/Inbox")]
    public void FolderPathDisplay_IsAPureStringTransformOfTheUrl(string url, string expected)
    {
        Assert.True(MapiItemUrl.TryBuildFolderPathDisplay(url, out string? path));
        Assert.Equal(expected, path);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("file:///c:/temp")]
    [InlineData("csc://x/y")]
    public void FolderPathDisplay_RejectsNonMapiInput(string? url)
    {
        Assert.False(MapiItemUrl.TryBuildFolderPathDisplay(url, out string? path));
        Assert.Null(path);
    }

    // --------------------------------------------------------------- primary stores

    [Fact]
    public void PrimaryStore_WithoutFolder_IsTheBareStoreScope()
    {
        FolderScopeResolution r = FolderPathScopes.OfPrimary(PrimaryPrefix, folder: null, includeSubfolders: true);

        Assert.Equal(FolderScopeKind.WholeStore, r.Kind);
        Assert.Equal(PrimaryPrefix, r.Scope);
        Assert.Null(r.FolderPaths);
        Assert.False(r.IsDelegateStore);
        Assert.Null(r.RequestedFolder);
    }

    [Fact]
    public void PrimaryStore_IncludeSubfolders_KeepsTodaysRecursiveScope_Unchanged()
    {
        FolderScopeResolution r = FolderPathScopes.OfPrimary(PrimaryPrefix, "Inbox/Fun", includeSubfolders: true);

        Assert.Equal(FolderScopeKind.PrimaryRecursive, r.Kind);
        Assert.Equal(PrimaryPrefix + "/0/Inbox/Fun", r.Scope);
        // SCOPE= takes in the subfolders by itself, so nothing else is needed.
        Assert.Null(r.FolderPaths);
        Assert.Equal(PrimaryPrefix, r.StoreScope);
    }

    [Fact]
    public void PrimaryStore_ExcludeSubfolders_AddsOneFolderPathEquality()
    {
        FolderScopeResolution r = FolderPathScopes.OfPrimary(PrimaryPrefix, "Inbox/Fun", includeSubfolders: false);

        Assert.Equal(FolderScopeKind.PrimaryNonRecursive, r.Kind);
        Assert.Equal(PrimaryPrefix + "/0/Inbox/Fun", r.Scope);
        Assert.NotNull(r.FolderPaths);
        Assert.Equal(new[] { "/alice@example.com/Inbox/Fun" }, r.FolderPaths!);
    }

    [Fact]
    public void PrimaryStore_ApostropheInAFolderName_ResolvesInsteadOfThrowing()
    {
        FolderScopeResolution r = FolderPathScopes.OfPrimary(PrimaryPrefix, "Clients/O'Brien", includeSubfolders: false);

        Assert.Equal(PrimaryPrefix + "/0/Clients/O'Brien", r.Scope);
        Assert.Equal(new[] { "/alice@example.com/Clients/O'Brien" }, r.FolderPaths!);
    }

    // -------------------------------------------------------------- delegate stores

    [Fact]
    public void DelegateStore_WithoutFolder_ScopesTheDelegateRoot_WithNoFilter()
    {
        // The root scope takes in every folder of that flat mailbox already. A filter would only narrow it.
        foreach (bool includeSubfolders in new[] { true, false })
        {
            FolderScopeResolution r = FolderPathScopes.OfDelegate(
                DelegatePrefix, folder: null, includeSubfolders, comFolderPaths: new[] { "Inbox", "Inbox/Old" });

            Assert.Equal(FolderScopeKind.WholeStore, r.Kind);
            Assert.Equal(DelegatePrefix, r.Scope);
            Assert.Null(r.FolderPaths);
            Assert.True(r.IsDelegateStore);
        }
    }

    [Fact]
    public void DelegateStore_NeverBuildsANestedUrl_TheDefectThisFixExists_For()
    {
        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Inbox/20251015", includeSubfolders: false, comFolderPaths: new[] { "Inbox", "Inbox/20251015" });

        // DelegatePrefix + "/Inbox/20251015" does not exist in the index and would return no rows and no error.
        Assert.Equal(DelegatePrefix, r.Scope);
        Assert.DoesNotContain("/Inbox/20251015", r.Scope, StringComparison.Ordinal);

        // The right form: the scope of the whole mailbox and the folder's own name below it.
        Assert.Equal(FolderScopeKind.DelegateFlat, r.Kind);
        Assert.Equal(new[] { "/alice@example.com/Sam Delegate/20251015" }, r.FolderPaths!);
    }

    [Fact]
    public void DelegateStore_IncludeSubfolders_OrsTheSubtreesLeafNames()
    {
        string[] tree =
        {
            "Inbox", "Inbox/20251015", "Inbox/tutanota deleted items", "Inbox/20251015/deeper",
            "Archive", "Sent Items",
        };

        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Inbox", includeSubfolders: true, comFolderPaths: tree);

        Assert.Equal(FolderScopeKind.DelegateFlat, r.Kind);
        Assert.Equal(DelegatePrefix, r.Scope);
        Assert.Equal(
            new[]
            {
                "/alice@example.com/Sam Delegate/Inbox",
                "/alice@example.com/Sam Delegate/20251015",
                "/alice@example.com/Sam Delegate/tutanota deleted items",
                "/alice@example.com/Sam Delegate/deeper",
            },
            r.FolderPaths!);

        // Folders outside the one that was asked for stay out.
        Assert.DoesNotContain("/alice@example.com/Sam Delegate/Archive", r.FolderPaths!);
        Assert.NotEqual(FolderScopeKind.DelegateWidened, r.Kind);
    }

    [Fact]
    public void DelegateStore_ExcludeSubfolders_MatchesTheLeafAlone()
    {
        string[] tree = { "Inbox", "Inbox/20251015", "Inbox/tutanota deleted items" };

        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Inbox", includeSubfolders: false, comFolderPaths: tree);

        Assert.Equal(new[] { "/alice@example.com/Sam Delegate/Inbox" }, r.FolderPaths!);
    }

    [Fact]
    public void DelegateStore_WithoutAFolderTree_WidensRatherThanNarrowingOnAGuess()
    {
        // Without Outlook the names of the subfolders are not known. With the folder's own name alone the query would leave
        // out the subfolders that were asked for, without a word. So it takes the whole mailbox: a hit from outside the
        // folder is taken out afterwards (SearchedPlaces).
        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Inbox", includeSubfolders: true, comFolderPaths: null);

        Assert.Equal(FolderScopeKind.DelegateWidened, r.Kind);
        Assert.Null(r.FolderPaths);
        Assert.Equal(DelegatePrefix, r.Scope);
    }

    [Fact]
    public void DelegateStore_WithoutAFolderTree_StillNarrowsWhenSubfoldersAreExcluded()
    {
        // One folder alone needs no list of folders: its name is in the request.
        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Inbox/20251015", includeSubfolders: false, comFolderPaths: null);

        Assert.Equal(FolderScopeKind.DelegateFlat, r.Kind);
        Assert.Equal(new[] { "/alice@example.com/Sam Delegate/20251015" }, r.FolderPaths!);
    }

    [Fact]
    public void DelegateStore_OverlongSubtree_WidensInsteadOfEmittingADoomedOrSet()
    {
        // Windows Search fails outright at about 100 paths in one query.
        Assert.Equal(40, FolderScopeResolver.DelegateFolderOrSetCap);

        List<string> tree = new() { "Big" };
        for (int i = 0; i < FolderScopeResolver.DelegateFolderOrSetCap + 5; i++)
        {
            tree.Add("Big/child" + i);
        }

        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Big", includeSubfolders: true, comFolderPaths: tree);

        Assert.Equal(FolderScopeKind.DelegateWidened, r.Kind);
        Assert.Null(r.FolderPaths);
    }

    [Fact]
    public void DelegateStore_ExactlyAtTheCap_StillNarrows()
    {
        List<string> tree = new() { "Big" };
        for (int i = 0; i < FolderScopeResolver.DelegateFolderOrSetCap - 1; i++)
        {
            tree.Add("Big/child" + i);
        }

        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Big", includeSubfolders: true, comFolderPaths: tree);

        Assert.Equal(FolderScopeKind.DelegateFlat, r.Kind);
        Assert.Equal(FolderScopeResolver.DelegateFolderOrSetCap, r.FolderPaths!.Count);
    }

    [Fact]
    public void DelegateStore_DuplicateLeavesInsideOneSubtree_CollapseToOneEquality()
    {
        // Both stand under one path in the index. Naming it twice would only bring the query nearer to that limit.
        string[] tree = { "Root", "Root/a/Conflicts", "Root/b/Conflicts", "Root/a", "Root/b" };

        FolderScopeResolution r = FolderPathScopes.OfDelegate(
            DelegatePrefix, "Root", includeSubfolders: true, comFolderPaths: tree);

        Assert.Single(r.FolderPaths!, p => p.EndsWith("/Conflicts", StringComparison.Ordinal));
    }

    // ------------------------------------------------------- a delegate folder given as its NAMES

    [Fact]
    public void DelegateStore_AFolderWhoseNameHoldsASlash_IsMatchedByItsWholeName_AndItsSubtreeByName()
    {
        // The folder Inbox > "a/b" and the folders Inbox > a > b have the same joined path, Inbox/a/b. The index files the
        // first under "a/b". What stands after the last '/' of the joined path is "b", the other folder's name. So the
        // folder comes as its names, and so do the folders of the mailbox.
        IReadOnlyList<IReadOnlyList<string>> tree = new IReadOnlyList<string>[]
        {
            new[] { "Inbox" },
            new[] { "Inbox", "a/b" },
            new[] { "Inbox", "a/b", "deeper" },
            new[] { "Inbox", "a" },
            new[] { "Inbox", "a", "b" },
        };

        FolderScopeResolution own = FolderScopeResolver.ForDelegateStoreSegments(
            DelegatePrefix, new[] { "Inbox", "a/b" }, includeSubfolders: false, tree);
        Assert.Equal(FolderScopeKind.DelegateFlat, own.Kind);
        Assert.Equal(DelegatePrefix, own.Scope);
        Assert.Equal(new[] { "/alice@example.com/Sam Delegate/a/b" }, own.FolderPaths!);
        Assert.Equal("Inbox/a/b", own.RequestedFolder);

        FolderScopeResolution deep = FolderScopeResolver.ForDelegateStoreSegments(
            DelegatePrefix, new[] { "Inbox", "a/b" }, includeSubfolders: true, tree);
        Assert.Equal(
            new[] { "/alice@example.com/Sam Delegate/a/b", "/alice@example.com/Sam Delegate/deeper" },
            deep.FolderPaths!);

        // The joined path of folder a is the beginning of "Inbox/a/b", but the sibling "a/b" and what is in it are not
        // below a.
        FolderScopeResolution a = FolderScopeResolver.ForDelegateStoreSegments(
            DelegatePrefix, new[] { "Inbox", "a" }, includeSubfolders: true, tree);
        Assert.Equal(
            new[] { "/alice@example.com/Sam Delegate/a", "/alice@example.com/Sam Delegate/b" },
            a.FolderPaths!);
    }

    [Fact]
    public void DelegateStore_ANameThatBeginsOrEndsWithASpaceOrASlash_IsKeptWhole_InTheFolderEquality()
    {
        // Outlook keeps a space or a '/' at either end of a name, and so does the index in a display path. A joined path
        // trims them off, so the names are used.
        IReadOnlyList<IReadOnlyList<string>> tree = new IReadOnlyList<string>[]
        {
            new[] { "Inbox" }, new[] { "Inbox", "Fun " }, new[] { "Inbox", "trail/" }, new[] { " lead" },
        };

        Assert.Equal(
            new[] { "/alice@example.com/Sam Delegate/Fun " },
            FolderScopeResolver.ForDelegateStoreSegments(DelegatePrefix, new[] { "Inbox", "Fun " }, false, tree).FolderPaths!);
        Assert.Equal(
            new[] { "/alice@example.com/Sam Delegate/trail/" },
            FolderScopeResolver.ForDelegateStoreSegments(DelegatePrefix, new[] { "Inbox", "trail/" }, false, tree).FolderPaths!);
        Assert.Equal(
            new[] { "/alice@example.com/Sam Delegate/ lead" },
            FolderScopeResolver.ForDelegateStoreSegments(DelegatePrefix, new[] { " lead" }, true, tree).FolderPaths!);
        Assert.Equal(" lead", FolderScopeResolver.ForDelegateStoreSegments(DelegatePrefix, new[] { " lead" }, true, tree).RequestedFolder);
    }

    [Fact]
    public void DelegateStore_ByNames_WithoutAFolderTree_StillWidensAndNarrowsAsBefore()
    {
        FolderScopeResolution widened = FolderScopeResolver.ForDelegateStoreSegments(
            DelegatePrefix, new[] { "Inbox", "a/b" }, includeSubfolders: true, comFolderSegments: null);
        Assert.Equal(FolderScopeKind.DelegateWidened, widened.Kind);

        FolderScopeResolution narrowed = FolderScopeResolver.ForDelegateStoreSegments(
            DelegatePrefix, new[] { "Inbox", "a/b" }, includeSubfolders: false, comFolderSegments: null);
        Assert.Equal(new[] { "/alice@example.com/Sam Delegate/a/b" }, narrowed.FolderPaths!);
        Assert.Equal(FolderScopeKind.WholeStore, FolderScopeResolver.ForDelegateStoreSegments(DelegatePrefix, null, true, null).Kind);
    }
}
