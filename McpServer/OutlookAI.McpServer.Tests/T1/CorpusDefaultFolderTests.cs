// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the corpus tool finds a store's default folders (<see cref="CorpusDefaultFolders"/>), and that it files
/// nothing in a folder nobody can see (<see cref="CorpusFolderVisibility"/>).
/// <para>
/// In a data file <c>GetDefaultFolder</c> makes a folder that is missing, and for one without an Inbox it returns the
/// nameless root above the folders that Outlook shows. Items filed there are out of sight. So on a data file the tool
/// calls it only for a folder that <c>PR_VALID_FOLDER_MASK</c> proves is there, which is the rule of
/// <see cref="SpecialFolders"/>.
/// </para>
/// <para>
/// The store is made up and records every such call.
/// </para>
/// </summary>
public sealed class CorpusDefaultFolderTests
{
    private const int Calendar = CorpusItemKinds.CalendarFolderId;
    private const int Contacts = CorpusItemKinds.ContactsFolderId;
    private const int Tasks = CorpusItemKinds.TasksFolderId;
    private const int Drafts = CorpusItemKinds.DraftsFolderId;

    [Fact]
    public void TheDesignations_AreTheMsOxosfldPropertiesOfEachFolder()
    {
        // The properties that hold the entry ids of the Calendar, Contacts and Tasks folders ([MS-OXOSFLD]), each
        // binary. With a wrong one a Calendar that is there reads as missing, and the build files its items in a
        // stand-in beside it.
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x36D00102", CorpusDefaultFolders.DesignationSchema(Calendar));
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x36D10102", CorpusDefaultFolders.DesignationSchema(Contacts));
        Assert.Equal("http://schemas.microsoft.com/mapi/proptag/0x36D40102", CorpusDefaultFolders.DesignationSchema(Tasks));

        // Mail folders are found by SpecialFolders, so they have none here.
        foreach (int mailFolder in new[] { Drafts, SpecialFolders.OlFolderInbox, SpecialFolders.OlFolderSentMail,
            SpecialFolders.OlFolderDeletedItems, SpecialFolders.OlFolderOutbox, SpecialFolders.OlFolderJunk })
        {
            Assert.Null(CorpusDefaultFolders.DesignationSchema(mailFolder));
        }
    }

    [Theory]
    [InlineData(Calendar)]
    [InlineData(Contacts)]
    [InlineData(Tasks)]
    public void APstWhoseInboxDesignatesTheFolder_ResolvesIt_WithoutEverAskingForItByKind(int folderId)
    {
        FakeStore pst = FakeStore.PstWithInbox();
        object designated = pst.AddFolder(Bytes(folderId));
        pst.InboxProperties[CorpusDefaultFolders.DesignationSchema(folderId)!] = PropertyRead.Found(Bytes(folderId));

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(pst, folderId, out object? folder));
        Assert.Same(designated, folder);
        Assert.Equal(new[] { SpecialFolders.OlFolderInbox }, pst.GetDefaultFolderCalls);
        Assert.Contains(pst.Inbox, pst.Released);
    }

    [Fact]
    public void AStoreWithNoInboxAndNoDesignation_IsAbsent_AndNothingIsAskedFor()
    {
        // A data file attached with AddStoreEx, which has no Inbox. The build puts the items in a stand-in;
        // GetDefaultFolder(9) would make a Calendar.
        FakeStore pst = FakeStore.PstWithInbox();
        pst.ValidMask = SpecialFolders.FolderIpmWastebasketValid;

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(pst, Calendar, out object? folder));
        Assert.Null(folder);
        Assert.Empty(pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void AnInboxWithoutTheDesignation_IsAbsent_UnlessTheStoreObjectCarriesIt()
    {
        FakeStore pst = FakeStore.PstWithInbox();
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(pst, Contacts, out _));

        object designated = pst.AddFolder(Bytes(Contacts));
        pst.StoreProperties[CorpusDefaultFolders.ContactEntryIdSchema] = PropertyRead.Found(Bytes(Contacts));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(pst, Contacts, out object? folder));
        Assert.Same(designated, folder);
        Assert.DoesNotContain(Contacts, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void ADesignationThatWillNotRead_IsUnreadable_NeverAbsent()
    {
        // Read as missing, a folder that could not be read would be skipped by a census that has to count it, and
        // would get a stand-in beside it in a build.
        FakeStore pst = FakeStore.PstWithInbox();
        pst.InboxProperties[CorpusDefaultFolders.TaskEntryIdSchema] = PropertyRead.Failure();

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Unreadable, CorpusDefaultFolders.Resolve(pst, Tasks, out object? folder));
        Assert.Null(folder);
        Assert.DoesNotContain(Tasks, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void AMaskThatWillNotRead_IsUnreadable_AndTheInboxIsNotAskedForEither()
    {
        FakeStore pst = FakeStore.PstWithInbox();
        pst.ValidMask = null;

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Unreadable, CorpusDefaultFolders.Resolve(pst, Calendar, out _));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Unreadable, CorpusDefaultFolders.Resolve(pst, SpecialFolders.OlFolderInbox, out _));
        Assert.Empty(pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void ADesignatedFolderThatIsGone_IsAbsent_AndOneThatWillNotOpen_IsUnreadable()
    {
        FakeStore pst = FakeStore.PstWithInbox();
        pst.InboxProperties[CorpusDefaultFolders.AppointmentEntryIdSchema] = PropertyRead.Found(Bytes(Calendar));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(pst, Calendar, out _));

        pst.OpenFails = true;
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Unreadable, CorpusDefaultFolders.Resolve(pst, Calendar, out _));
        Assert.DoesNotContain(Calendar, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void Drafts_GoesThroughSpecialFolders_AndIsNotAskedForByKindEither()
    {
        FakeStore pst = FakeStore.PstWithInbox();
        object drafts = pst.AddFolder(Bytes(Drafts));
        pst.InboxProperties[SpecialFolders.DraftsEntryIdSchema] = PropertyRead.Found(Bytes(Drafts));

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(pst, Drafts, out object? folder));
        Assert.Same(drafts, folder);
        Assert.DoesNotContain(Drafts, pst.GetDefaultFolderCalls);
    }

    [Fact]
    public void EveryMailFolder_IsSpecialFoldersAnswer_SoAPstIsNeverAskedForOneItLacks()
    {
        // A data file with Deleted Items alone. No other mail folder is asked for, because asking would make it. Junk
        // Email is found through a property of the Inbox, which is not there.
        FakeStore bystander = FakeStore.PstWithInbox();
        bystander.ValidMask = SpecialFolders.FolderIpmWastebasketValid;

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(bystander, SpecialFolders.OlFolderInbox, out _));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(bystander, SpecialFolders.OlFolderSentMail, out _));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(bystander, SpecialFolders.OlFolderOutbox, out _));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Absent, CorpusDefaultFolders.Resolve(bystander, SpecialFolders.OlFolderJunk, out _));
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(bystander, SpecialFolders.OlFolderDeletedItems, out object? deleted));
        Assert.NotNull(deleted);
        Assert.Equal(new[] { SpecialFolders.OlFolderDeletedItems }, bystander.GetDefaultFolderCalls);

        // A store whose mask proves the Inbox is asked for exactly that.
        FakeStore hub = FakeStore.PstWithInbox();
        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(hub, SpecialFolders.OlFolderInbox, out object? inbox));
        Assert.Same(hub.Inbox, inbox);
        Assert.Equal(new[] { SpecialFolders.OlFolderInbox }, hub.GetDefaultFolderCalls);
    }

    [Fact]
    public void AnExchangeMailbox_IsResolvedAsSpecialFoldersResolvesIt()
    {
        // An Exchange mailbox has all of its default folders, so each is asked for by kind, as the product does.
        FakeStore exchange = FakeStore.PstWithInbox();
        exchange.ExchangeStoreType = 0;

        Assert.Equal(OutlookComSession.DefaultFolderResolution.Resolved, CorpusDefaultFolders.Resolve(exchange, Calendar, out object? folder));
        Assert.NotNull(folder);
        Assert.Equal(new[] { Calendar }, exchange.GetDefaultFolderCalls);
    }

    [Fact]
    public void TheStandInForAnyFolder_IsNamedSoReindexAttributesItToThatFolder()
    {
        // The build puts what would go in a missing folder into a child of the root with this name, and a reindex
        // without a manifest reads the folder back from the name.
        foreach (int folderId in new[] { SpecialFolders.OlFolderInbox, SpecialFolders.OlFolderSentMail, Calendar, Contacts, Tasks, Drafts })
        {
            string name = CorpusFolderIds.StandInName(folderId);
            Assert.StartsWith(CorpusManifest.CreatedFolderPrefix + "-", name, StringComparison.Ordinal);
            Assert.Equal(folderId, CorpusFolderIds.ForCreatedFolder(null, name, null));
        }
    }

    // ================================================================ visibility

    private const string Root = "00000000ROOT";

    [Fact]
    public void AFolderUnderTheRootFolder_IsVisible_AtAnyDepth()
    {
        Assert.True(CorpusFolderVisibility.IsVisible("Inbox", new[] { Root }, Root));
        Assert.True(CorpusFolderVisibility.IsVisible("Projects", new[] { "INBOX", Root }, Root));
        Assert.True(CorpusFolderVisibility.IsVisible("Deep", new[] { "C", "B", "A", Root.ToLowerInvariant() }, Root));
    }

    [Fact]
    public void WhatGetDefaultFolderReturnedForTheBystandersInbox_IsNotVisible()
    {
        // What GetDefaultFolder answers for the Inbox of a data file without one: a root without a name, whose parent
        // is no folder.
        Assert.False(CorpusFolderVisibility.IsVisible(string.Empty, new string?[] { null }, Root));
        Assert.False(CorpusFolderVisibility.IsVisible(null, Array.Empty<string?>(), Root));

        // A folder with a name below that root is not visible either.
        Assert.False(CorpusFolderVisibility.IsVisible("Projects", new[] { "NONIPMROOT", null }, Root));
        Assert.False(CorpusFolderVisibility.IsVisible("Projects", new[] { "NONIPMROOT" }, Root));
    }

    [Fact]
    public void AFolderIsNotVisible_WhenTheRootCannotBeRead_OrItsNameIsBlank()
    {
        Assert.False(CorpusFolderVisibility.IsVisible("Inbox", new[] { Root }, null));
        Assert.False(CorpusFolderVisibility.IsVisible("Inbox", new[] { Root }, string.Empty));
        Assert.False(CorpusFolderVisibility.IsVisible("   ", new[] { Root }, Root));

        // A chain broken before the root is not a chain that reached it.
        Assert.False(CorpusFolderVisibility.IsVisible("Inbox", new string?[] { "A", null, Root }, Root));
        Assert.Throws<ArgumentNullException>(() => CorpusFolderVisibility.IsVisible("Inbox", null!, Root));
    }

    private static byte[] Bytes(int seed) => new byte[] { 0, 0, 0, 0, (byte)seed, 0x42, 0x42, 0x42 };

    /// <summary>A store that answers from dictionaries and records what it was asked.</summary>
    private sealed class FakeStore : ISpecialFolderStore
    {
        private readonly Dictionary<string, object> _foldersByHex = new(StringComparer.OrdinalIgnoreCase);

        public object Inbox { get; } = new object();

        public int? ValidMask { get; set; }

        public bool OpenFails { get; set; }

        public Dictionary<string, PropertyRead> InboxProperties { get; } = new(StringComparer.Ordinal);

        public Dictionary<string, PropertyRead> StoreProperties { get; } = new(StringComparer.Ordinal);

        public List<int> GetDefaultFolderCalls { get; } = new();

        public List<object?> Released { get; } = new();

        public int? ExchangeStoreType { get; set; } = StoreTypes.NotExchange;

        public static FakeStore PstWithInbox() => new()
        {
            ValidMask = SpecialFolders.FolderIpmInboxValid | SpecialFolders.FolderIpmOutboxValid
                | SpecialFolders.FolderIpmWastebasketValid | SpecialFolders.FolderIpmSentmailValid,
        };

        public object AddFolder(byte[] entryId)
        {
            object folder = new object();
            _foldersByHex[Convert.ToHexString(entryId)] = folder;
            return folder;
        }

        public PropertyRead ReadStoreProperty(string schemaName)
        {
            if (schemaName == SpecialFolders.ValidFolderMaskSchema)
            {
                return ValidMask == null ? PropertyRead.Failure() : PropertyRead.Found(ValidMask.Value);
            }

            return StoreProperties.TryGetValue(schemaName, out PropertyRead read) ? read : PropertyRead.Missing();
        }

        public PropertyRead ReadFolderProperty(object folder, string schemaName)
            => ReferenceEquals(folder, Inbox) && InboxProperties.TryGetValue(schemaName, out PropertyRead read)
                ? read
                : PropertyRead.Missing();

        // No true root is modelled here: the IPM subtree names no parent, so the root carrier adds nothing.
        public PropertyRead ReadRootFolderProperty(string schemaName) => PropertyRead.Missing();

        public object? GetDefaultFolder(int olDefaultFolderId)
        {
            GetDefaultFolderCalls.Add(olDefaultFolderId);
            return olDefaultFolderId == SpecialFolders.OlFolderInbox ? Inbox : new object();
        }

        public PropertyReadStatus OpenFolder(string entryIdHex, out object? folder)
        {
            folder = null;
            if (OpenFails)
            {
                return PropertyReadStatus.Failed;
            }

            if (_foldersByHex.TryGetValue(entryIdHex, out object? found))
            {
                folder = found;
                return PropertyReadStatus.Found;
            }

            return PropertyReadStatus.NotFound;
        }

        public IReadOnlyList<string>? ListRootChildEntryIds() => Array.Empty<string>();

        public string? EntryIdOf(object folder) => null;

        public object? ParentOf(object folder) => null;

        public bool IsSession(object parent) => false;

        public string? RootEntryId => null;

        public SpecialFolderFacts Describe(object folder) => new(null, null, null, null, null);

        public void Release(object? comObject) => Released.Add(comObject);
    }
}
