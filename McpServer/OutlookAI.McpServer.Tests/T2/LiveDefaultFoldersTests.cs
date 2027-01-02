// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A mailbox's default folders as the mailbox itself names them, against what Outlook says. The check of new mail opens
/// those folders and skips the ones without an item, so a wrong one would hide a new mail. Read-only. On the Exchange
/// machine one of the mailboxes is real, so the output calls them by number.
/// </summary>
[Collection(LiveCollections.ShowInOutlook)]
[Trait("Category", "Live")]
public sealed class LiveDefaultFoldersTests
{
    private const int MostMailsPerFolder = 50;
    private static readonly TimeSpan[] Windows = { TimeSpan.FromMinutes(10), TimeSpan.FromDays(2), TimeSpan.FromDays(60) };

    private readonly LiveShowInOutlookFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDefaultFoldersTests(LiveShowInOutlookFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private OutlookComSession Session => _fixture.VerifySession;

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public void AMailboxNamesItsDefaultFolders_AsOutlookDoes_WithTheSameNumberOfItems() => CompareFolders(_ => true);

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void ASharedMailboxNamesItsDefaultFolders_AsOutlookDoes_WithTheSameNumberOfItems() => CompareFolders(IsShared);

    private void CompareFolders(Func<ComStoreDetail, bool> which)
    {
        int[] kinds = OutlookComSession.DefaultSweepFolders.Select(f => f.FolderId).ToArray();
        string profile = Session.GetProfileName();
        List<string> wrong = new();
        int compared = 0;
        foreach ((string mailbox, ComStoreDetail store) in Mailboxes(which))
        {
            Stopwatch clock = Stopwatch.StartNew();
            IReadOnlyDictionary<int, DefaultFolder> own = DefaultFolders.Read(
                profile, new[] { new ComMailboxToCount(store.StoreId, store.RootFolderEntryId, isShared: IsShared(store)) }, kinds, MapiQuestions.TimeLimitMs)[0];
            long ms = clock.ElapsedMilliseconds;
            IReadOnlyDictionary<int, (string Id, string Name)> outlooks = LiveOutlookTestMailer.DefaultFoldersOf(store.StoreId, kinds);
            foreach (int kind in own.Keys)
            {
                if (!outlooks.TryGetValue(kind, out (string Id, string Name) known))
                {
                    wrong.Add($"{mailbox}: Outlook has no folder {kind}");
                    continue;
                }

                compared++;
                if (!OutlookIds.OneFolder.Equals(own[kind].EntryId, known.Id) || own[kind].Name != known.Name)
                {
                    wrong.Add($"{mailbox}: folder {kind} is another one than Outlook's, or has another name");
                }

                long? items = Session.CountFolders(store.StoreId, store.ProfilePosition, known.Id, false, 1, untilMail: false, timeBudgetMs: 0).Folders.Single().Items;
                if (own[kind].Items != items)
                {
                    wrong.Add($"{mailbox}: folder {kind} has {items} items in Outlook and {own[kind].Items} by the mailbox");
                }
            }

            _output.WriteLine(
                $"{mailbox}: folders [{string.Join(", ", own.Select(f => f.Key + " with " + f.Value.Items))}] by the mailbox in {ms} ms, "
                + $"[{string.Join(", ", outlooks.Keys)}] by Outlook");
        }

        Assert.True(wrong.Count == 0, string.Join(Environment.NewLine, wrong));
        Assert.True(compared >= kinds.Length, compared + " folders show too little");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public void TheCheckOfNewMail_FindsWhatOutlookFindsFolderByFolder() => CompareNewMail(_ => true);

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void TheCheckOfNewMail_FindsWhatOutlookFindsFolderByFolder_InASharedMailbox() => CompareNewMail(IsShared);

    private void CompareNewMail(Func<ComStoreDetail, bool> which)
    {
        int[] kinds = OutlookComSession.DefaultSweepFolders.Select(f => f.FolderId).ToArray();
        List<string> wrong = new();
        int mails = 0;
        foreach ((string mailbox, ComStoreDetail store) in Mailboxes(which))
        {
            string[] folders = LiveOutlookTestMailer.DefaultFoldersOf(store.StoreId, kinds).Values.Select(f => f.Id).ToArray();
            foreach (TimeSpan window in Windows)
            {
                DateTime since = DateTime.UtcNow - window;
                string[] One(string folder) => Session.SweepFoldersNewerThan(
                    since, MostMailsPerFolder, includeBodies: false, onlyStore: null, includeSubfolders: false, folderEntryId: folder).Items.Select(m => m.EntryId).ToArray();
                Dictionary<string, string[]> before = folders.ToDictionary(f => f, One, StringComparer.OrdinalIgnoreCase);
                Stopwatch clock = Stopwatch.StartNew();
                ComSweepResult whole = Session.SweepFoldersNewerThan(
                    since, MostMailsPerFolder, includeBodies: false, onlyStore: new SweptStore(store.StoreId),
                    perStoreSinceUtc: new Dictionary<string, DateTime> { [store.StoreId] = since }); // as for a store in the index, so that a shared one counts as on this PC
                long ms = clock.ElapsedMilliseconds;
                Assert.Equal(folders.Length, whole.FoldersSwept);
                ILookup<string, string> found = whole.Items.ToLookup(m => m.FolderEntryId!, m => m.EntryId, OutlookIds.OneFolder);
                foreach (string folder in folders)
                {
                    // A folder in which something came in, or out, between the two answers of Outlook proves nothing.
                    if (before[folder].SequenceEqual(One(folder)) && !before[folder].ToHashSet().SetEquals(found[folder]))
                    {
                        wrong.Add($"{mailbox}, {window}: {before[folder].Length} mails by the folder, {found[folder].Count()} by the check");
                    }
                }

                mails += whole.Items.Count;
                _output.WriteLine($"{mailbox}, the last {window}: {whole.Items.Count} mails of {before.Values.Sum(m => m.Length)} in {whole.FoldersSwept} folders, {ms} ms");
            }
        }

        Assert.True(wrong.Count == 0, string.Join(Environment.NewLine, wrong));
        Assert.True(mails > 0, "no mail was found, which shows too little");
    }

    private static bool IsShared(ComStoreDetail store) => store.ExchangeStoreType == StoreTypes.DelegateMailbox;

    /// <summary>The mailboxes that open and stand in the profile once, as the check asks them itself.</summary>
    private IEnumerable<(string Name, ComStoreDetail Store)> Mailboxes(Func<ComStoreDetail, bool> which)
    {
        IReadOnlyList<ComStoreDetail> all = Session.GetStoreDetails();
        int[] twins = StoreTwins.KeptEntryOf(all);
        return all.Where((s, i) => s.OpenFailure == null && twins[i] < 0 && !twins.Contains(i))
            .Select((s, i) => (Name: $"mailbox {i + 1} (Exchange type {s.ExchangeStoreType}, kept here {s.IsCachedExchange})", Store: s))
            .Where(m => which(m.Store));
    }
}
