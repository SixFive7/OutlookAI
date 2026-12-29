using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Which folders hold nothing for a check of new mail, as each mailbox itself says it and as Outlook does (question 260): a folder the
/// mailbox calls quiet is not read, so a wrong one would hide a new mail. Read-only. On the Exchange machine one of the mailboxes is real,
/// so the output calls them by number.
/// </summary>
[Collection(LiveCollections.Phase3)]
[Trait("Category", "Live")]
public sealed class LiveNewMailTablesTests
{
    private static readonly TimeSpan[] Windows = { TimeSpan.FromMinutes(10), TimeSpan.FromDays(2), TimeSpan.FromDays(60), TimeSpan.FromDays(3650) };

    private readonly LivePhase3Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveNewMailTablesTests(LivePhase3Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public void WhereAMailboxSaysThatNothingIsNew_OutlookFindsNothing_AndOnlyThere()
    {
        OutlookComSession session = _fixture.VerifySession;
        IReadOnlyList<ComStoreDetail> all = session.GetStoreDetails();
        int[] twins = StoreTwins.KeptEntryOf(all);
        ComStoreDetail[] stores = all.Where((s, i) => s.OpenFailure == null && twins[i] < 0 && !twins.Contains(i)).ToArray();
        (int Folder, bool Whole)[] folders = OutlookComSession.DefaultSweepFolders.Select(f => (f.FolderId, OutlookComSession.IsReadWhole(f.Kind))).ToArray();
        string profile = session.GetProfileName();
        List<string> wrong = new();
        int quietOnes = 0;
        int others = 0;
        for (int i = 0; i < stores.Length; i++)
        {
            ComStoreDetail store = stores[i];
            string mailbox = $"mailbox {i + 1} (Exchange type {store.ExchangeStoreType}, kept here {store.IsCachedExchange})";
            IReadOnlyDictionary<int, (string Id, string Name)> outlooks = LiveOutlookTestMailer.DefaultFoldersOf(store.StoreId, folders.Select(f => f.Folder).ToArray());
            foreach (TimeSpan window in Windows)
            {
                DateTime since = DateTime.UtcNow - window;
                IReadOnlyDictionary<int, QuietFolder> Ask() => NewMailTables.Read(
                    profile, new[] { new ComMailboxToCount(store.StoreId, store.RootFolderEntryId) }, new[] { since }, folders, MapiQuestions.TimeLimitMs)[0];
                Dictionary<int, bool> byOutlook = outlooks.ToDictionary(f => f.Key, f => HoldsNew(session, f.Value.Id, since));
                Stopwatch clock = Stopwatch.StartNew();
                IReadOnlyDictionary<int, QuietFolder> quiet = Ask();
                long ms = clock.ElapsedMilliseconds;
                foreach ((int folder, bool _) in folders)
                {
                    bool isQuiet = quiet.TryGetValue(folder, out QuietFolder said);
                    if (!outlooks.TryGetValue(folder, out (string Id, string Name) known))
                    {
                        if (isQuiet)
                        {
                            wrong.Add($"{mailbox}: folder {folder} is quiet, and Outlook has none");
                        }

                        continue;
                    }

                    if (isQuiet && (!string.Equals(said.EntryId, known.Id, StringComparison.OrdinalIgnoreCase) || said.Name != known.Name))
                    {
                        wrong.Add($"{mailbox}: folder {folder} is another folder than Outlook's, or has another name");
                    }

                    // A mail that came in between the two answers is on one side alone: only a folder that stays so is wrong.
                    if (isQuiet == byOutlook[folder] && isQuiet == HoldsNew(session, known.Id, since))
                    {
                        wrong.Add($"{mailbox}, {window}: folder {folder} is {(isQuiet ? "quiet, and Outlook finds something" : "not quiet, and Outlook finds nothing")}");
                    }

                    _ = isQuiet ? quietOnes++ : others++;
                }

                _output.WriteLine(
                    $"{mailbox}, since {window}: nothing in [{string.Join(", ", quiet.Keys)}], something in "
                    + $"[{string.Join(", ", byOutlook.Where(f => f.Value).Select(f => f.Key))}] by Outlook; {ms} ms");
            }
        }

        Assert.True(wrong.Count == 0, string.Join(Environment.NewLine, wrong));
        Assert.True(quietOnes > 0 && others > 0, $"{quietOnes} quiet and {others} others show too little");
    }

    /// <summary>Outlook's own answer: the check of this folder alone, which asks nobody but Outlook.</summary>
    private static bool HoldsNew(OutlookComSession session, string folderId, DateTime since)
    {
        ComSweepResult sweep = session.SweepFoldersNewerThan(since, 1, includeBodies: false, onlyStore: null, includeSubfolders: false, folderEntryId: folderId);
        Assert.Equal(1, sweep.FoldersSwept);
        return sweep.Items.Count > 0 || sweep.RowsUnreadable > 0;
    }
}
