// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The index files a mail in a subfolder of a shared mailbox as if that folder stood right below the top: a mail in
/// <c>Archive/SomeFolder</c> is under <c>&lt;host&gt;/1/&lt;delegate&gt;/SomeFolder</c>, a place Outlook does not have. Such a hit
/// must open all the same. Without this, read, save_attachment, open_in_outlook and thread fail on every mail in a subfolder of
/// a shared mailbox.
/// <para>
/// The shared mailbox is only read: nothing is written there. The output has counts and folder names, and no subject, sender or
/// text.
/// </para>
/// <para>
/// When there is nothing to check - no probe in the settings, or a folder tree that does not list the probe folder below another
/// folder - the test fails on a Production profile and prints <c>PROVED NOTHING:</c> on a Portable one.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveStaleIndexRowTests
{
    /// <summary>
    /// How long the folder tree may take to list the probe folder below another folder. Exchange gives Outlook the folders of a
    /// shared mailbox little by little: the same nested folder stood in one listing and was missing in the next, minutes apart,
    /// so a wait of seconds would read the same tree again. Five minutes is also the most the product gives one call to Outlook
    /// (<c>ComOperationBudgets.OperationDeadlineMs</c>). A tree that lists the folder ends the wait at the first look. One that
    /// never does still fails the test on a Production profile. Every run prints how long it took.
    /// </summary>
    internal const int NestedListingWaitSeconds = 300;

    /// <summary>
    /// Between two looks. Each reads the names of tens of folders, and Exchange needs some time to change anything.
    /// </summary>
    internal const int NestedListingPollSeconds = 15;
    /// <summary>
    /// What the test needs, as the failure on a Production profile names it. A folder at the top of the tree does not do: for that
    /// one the index's path is the real one.
    /// </summary>
    internal const string NestedPathPopulation =
        "a nested path for the probe folder in the delegate mailbox's folder tree as Outlook lists it right now";

    /// <summary>What somebody who reads a PROVED NOTHING line of this test can do about it.</summary>
    internal const string NestedPathRemedy =
        "Outlook fetches a delegate mailbox's folder tree bit by bit: the same nested folder can be listed in one walk "
        + "and be missing from the next, minutes later. So run it again once the tree is there. If Outlook never "
        + "lists the folder nested, 'delegateNestedFolderProbe' names a folder that is not nested, and it "
        + "needs one that is.";

    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveStaleIndexRowTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Requires", "ProbePopulation")]
    [Trait("Writes", "Nothing")]
    public void DelegateHitsInANestedFolder_AreReadable_ViaTheFlatLeafName()
    {
        DelegateNestedFolderProbeSettings? probe = _fixture.Settings.DelegateNestedFolderProbe;
        if (probe == null || string.IsNullOrWhiteSpace(probe.StoreDisplayName)
            || string.IsNullOrWhiteSpace(probe.FolderName))
        {
            // Without such a folder the test proves nothing. On a machine that should have one, the settings are wrong then, and
            // passing would hide it.
            _fixture.Settings.RequireProductionPopulation("a delegateNestedFolderProbe population");
            _output.WriteLine(
                "PROVED NOTHING: no delegateNestedFolderProbe configured on this machine, so the "
                + "positive half of this test did not run.");
            return;
        }

        if (!LiveSharedMailboxArrival.IsHere(_output, probe.StoreDisplayName))
        {
            _ = LivePopulationCoverage.Require(
                _fixture.Settings, Array.Empty<string>(), NestedPathPopulation, "the delegate leaf-name locator assertion", NestedPathRemedy, _output.WriteLine);
            return;
        }

        SearchOutcome outcome = _fixture.Service.SearchWhenReady(new SearchRequest
        {
            StoreId = LiveIds.StoreId(_fixture.Service, probe.StoreDisplayName),
            FolderId = LiveIds.FolderIdByName(_fixture.Service, probe.StoreDisplayName, probe.FolderName),
            Top = 3,
            SnippetChars = 0,
        });

        _output.WriteLine($"delegate nested probe: {outcome.Hits.Count} hit(s).");
        Assert.NotEmpty(outcome.Hits);

        // The hit can only be opened when Outlook's folder tree lists the folder, and that can take a while. So the tree is asked
        // first, again and again for a limited time.
        using OutlookComSession verify = OutlookComSession.Connect(allowStartingOutlook: true);
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(NestedListingWaitSeconds);
        NestedListingWait listing = WaitForNestedListing(
            () => HitLocator.PathsTo(verify.ListFolderPaths(probe.StoreDisplayName, null, HitLocator.DelegateLeafWalkCap), probe.FolderName),
            wait.Budget,
            TimeSpan.FromSeconds(NestedListingPollSeconds),
            () => wait.Elapsed,
            Thread.Sleep);
        IReadOnlyList<IReadOnlyList<string>> matches = listing.Matches;
        _output.WriteLine($"COM leaf matches after {listing.Walks} walk(s) over {listing.Waited.TotalSeconds:F0} s: "
            + (matches.Count == 0
                ? "(none - the delegate hierarchy is not enumerable right now)"
                : string.Join(" | ", matches.Select(m => string.Join("/", m)))));

        // Without the folder in the tree the check below cannot run, and the test says so and does not just pass.
        IReadOnlyList<IReadOnlyList<string>> nested = LivePopulationCoverage.Require(
            _fixture.Settings,
            NestedPaths(matches),
            NestedPathPopulation,
            "the delegate leaf-name locator assertion",
            NestedPathRemedy,
            _output.WriteLine);
        if (nested.Count == 0)
        {
            return;
        }

        // The path in the index leads nowhere in Outlook, so the mail is found by the folder's name alone.
        ReadOutcome read = _fixture.Service.Read(outcome.Hits[0].Id, maxBodyChars: 0);
        _output.WriteLine($"read locatedVia={read.LocatedVia} in {read.LocateMs} ms; folder='{read.Folder}'.");

        Assert.False(string.IsNullOrEmpty(read.EntryId));
        Assert.Equal("delegateLeafName", read.LocatedVia);
    }

    /// <summary>
    /// The places of the folder that lie below another folder. One at the top of the tree is where the index says it is, so it
    /// tests nothing.
    /// </summary>
    internal static IReadOnlyList<IReadOnlyList<string>> NestedPaths(IReadOnlyList<IReadOnlyList<string>> matches)
    {
        ArgumentNullException.ThrowIfNull(matches);
        return matches.Where(m => m.Count > 1).ToList();
    }

    /// <summary>
    /// Reads the folder tree until it lists the probe folder below another folder (<see cref="NestedPaths"/>) or
    /// <paramref name="budget"/> is spent, and returns the last look. There is at least one look, and one more when the time
    /// runs out between two. The look, the clock and the sleep are handed in, so that <c>T1/LiveEarlyReturnGuardTests</c> runs
    /// this without a mailbox and without waiting.
    /// </summary>
    internal static NestedListingWait WaitForNestedListing(
        Func<IReadOnlyList<IReadOnlyList<string>>> walk,
        TimeSpan budget,
        TimeSpan poll,
        Func<TimeSpan> elapsed,
        Action<TimeSpan> sleep)
    {
        ArgumentNullException.ThrowIfNull(walk);
        ArgumentNullException.ThrowIfNull(elapsed);
        ArgumentNullException.ThrowIfNull(sleep);
        if (poll <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(poll), poll, "a wait between walks must be positive.");
        }

        int walks = 0;
        while (true)
        {
            IReadOnlyList<IReadOnlyList<string>> matches = walk();
            walks++;
            TimeSpan spent = elapsed();
            if (NestedPaths(matches).Count > 0 || spent >= budget)
            {
                return new NestedListingWait(matches, walks, spent);
            }

            TimeSpan left = budget - spent;
            sleep(left < poll ? left : poll);
        }
    }
}

/// <summary>
/// The last look of <see cref="LiveStaleIndexRowTests.WaitForNestedListing"/>, how many looks there were and how long they took.
/// </summary>
internal sealed record NestedListingWait(IReadOnlyList<IReadOnlyList<string>> Matches, int Walks, TimeSpan Waited);
