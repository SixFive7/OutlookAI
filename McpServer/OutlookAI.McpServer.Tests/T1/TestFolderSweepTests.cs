// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The sweep at a run's end looks for test folders every time, and says so when it could not look everywhere. Until 2026-12-28
/// it looked for them only once it had found a tagged item, and a folder that would not open was passed over in silence.
/// </summary>
public sealed class TestFolderSweepTests
{
    private const string Hub = "hub@example.invalid";
    private const string Bystander = "real-mailbox@example.invalid";

    private static readonly TestFolderReading None = new(0, 0, 0);

    [Fact]
    public void AStoreWithoutTestFolders_IsLookedAt_AndNothingIsRemoved()
    {
        Sweep sweep = Run(None);

        Assert.Empty(sweep.Refusals);
        Assert.Equal(0, sweep.Removals);
        Assert.Equal("test folders[" + Hub + "]: none", Assert.Single(sweep.Lines));
    }

    [Theory]
    [InlineData(1, 0)]
    [InlineData(0, 1)]
    public void ATestFolder_IsRemoved_WithNoTaggedItemAnywhere(int standing, int empty)
    {
        Sweep sweep = Run(new TestFolderReading(standing, empty, 0), None);

        Assert.Empty(sweep.Refusals);
        Assert.Equal(1, sweep.Removals);
        Assert.EndsWith("after their removal none", Assert.Single(sweep.Lines), StringComparison.Ordinal);
    }

    [Fact]
    public void ATestFolderThatStillStands_FailsTheRun()
    {
        Sweep sweep = Run(new TestFolderReading(2, 0, 0), new TestFolderReading(1, 0, 0));

        Assert.Contains("1 standing", Assert.Single(sweep.Refusals), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEmptyOneInDeletedItems_ThatOutlookKeepsUntilItRestarts_IsSaidAndPasses()
    {
        Sweep sweep = Run(new TestFolderReading(1, 0, 0), new TestFolderReading(0, 1, 0));

        Assert.Empty(sweep.Refusals);
        Assert.Contains("1 empty in Deleted Items until Outlook restarts", Assert.Single(sweep.Lines), StringComparison.Ordinal);
    }

    [Fact]
    public void APlaceThatWouldNotOpen_IsReadOnceMore_AndFailsTheRunWhenItStillDoesNot()
    {
        Assert.Empty(Run(new TestFolderReading(0, 0, 1), None).Refusals);

        Sweep twice = Run(new TestFolderReading(0, 0, 1), new TestFolderReading(0, 0, 1));
        Assert.Contains("1 place(s) in the folder tree would not open", Assert.Single(twice.Refusals), StringComparison.Ordinal);
        Assert.Equal(0, twice.Removals);
    }

    [Fact]
    public void TheWalkOfTheFolders_CountsWhatWouldNotOpen_AndGoesOn()
    {
        const string Test = LiveOutlookTestMailer.TestFolderNamePrefix;
        StandInFolder root = new("top")
        {
            Below =
            {
                new StandInFolder("Inbox") { Below = { new StandInFolder(Test + "-Nested") } },
                null,
                new StandInFolder("Archive") { ChildrenFail = true },
                new StandInFolder(Test + "-A"),
            },
        };
        List<(string EntryId, string Name, int Depth)> found = new();

        int notOpened = LiveOutlookTestMailer.CollectTestFolders(root, found, 0);

        Assert.Equal(2, notOpened);
        Assert.Equal(new[] { (Test + "-Nested", 1), (Test + "-A", 0) }, found.Select(f => (f.Name, f.Depth)));
    }

    private sealed record Sweep(IReadOnlyList<string> Refusals, IReadOnlyList<string> Lines, int Removals);

    /// <summary>One sweep of the hub, whose readings are the ones given in turn; the bystander may not even be read.</summary>
    private static Sweep Run(params TestFolderReading[] readings)
    {
        ArtifactSweepPlan plan = ArtifactSweepPolicy.Assess(
            new[] { Hub, Bystander }, new StoreWriteAllowlist(Hub, null, null, new[] { Bystander }));
        Queue<TestFolderReading> left = new(readings);
        List<string> lines = new();
        int removals = 0;
        IReadOnlyList<string> refusals = ArtifactSweepPolicy.SweepTestFolders(
            plan,
            store =>
            {
                Assert.Equal(Hub, store);
                return left.Dequeue();
            },
            store =>
            {
                Assert.Equal(Hub, store);
                removals++;
            },
            lines.Add);
        Assert.Empty(left);
        return new Sweep(refusals, lines, removals);
    }

    /// <summary>A folder as the walk asks it. A null among those below stands for one that will not open.</summary>
    internal sealed class StandInFolder
    {
        public StandInFolder(string name) => Name = name;

        public string Name { get; }

        public string EntryID => "id of " + Name;

        public List<StandInFolder?> Below { get; } = new();

        public bool ChildrenFail { get; init; }

        public StandInFolders Folders => ChildrenFail ? throw new COMException("The operation failed.") : new StandInFolders(Below);
    }

    internal sealed class StandInFolders
    {
        private readonly List<StandInFolder?> _folders;

        public StandInFolders(List<StandInFolder?> folders) => _folders = folders;

        public int Count => _folders.Count;

        public StandInFolder this[int position] => _folders[position - 1] ?? throw new COMException("The operation failed.");
    }
}
