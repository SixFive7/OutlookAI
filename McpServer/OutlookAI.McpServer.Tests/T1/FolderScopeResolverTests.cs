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
    // The URL has the codes of the index for % / \ * and ?, and the path the names themselves.
    [InlineData(PrimaryPrefix + "/0/Inbox/50%25 off", "/alice@example.com/Inbox/50% off")]
    [InlineData(PrimaryPrefix + "/0/a%2Fb/c%5Cd", "/alice@example.com/a/b/c\\d")]
    [InlineData(PrimaryPrefix + "/0/%252A", "/alice@example.com/%2A")]
    [InlineData("mapi16://" + Sid + "/q99 50%25 off%2A%3Fx($5159380d)", "/q99 50% off*?x")]
    [InlineData(PrimaryPrefix + "/1/Sam 50%25/Q%3F", "/alice@example.com/Sam 50%/Q?")]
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
    public void PrimaryStore_IncludeSubfolders_IsTheRecursiveScope()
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

    [Theory]
    [InlineData(null, FolderScopeKind.WholeStore)]
    [InlineData("Inbox/20251015", FolderScopeKind.DelegateFolder)]
    public void DelegateStore_IsAlwaysScopedToItsTop_AndNeverToANestedUrl(string? folder, FolderScopeKind kind)
    {
        // DelegatePrefix + "/Inbox/20251015" does not exist in the index and would return no rows and no error.
        FolderScopeResolution r = FolderScopeResolver.ForDelegateStore(DelegatePrefix + "/", folder);

        Assert.Equal((kind, DelegatePrefix, DelegatePrefix), (r.Kind, r.Scope, r.StoreScope));
        Assert.Equal((true, folder), (r.IsDelegateStore, r.RequestedFolder));

        // The folders' paths come with the comparison (FoldersAskedForTests).
        Assert.Null(r.FolderPaths);
    }
}
