// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2, cached Exchange, ONE-OFF: purges the one tagged leftover the maintainer confirmed by its EntryID from the
/// Exchange VM's bystander mailbox's Deleted Items (Q138, confirmed 2026-11-18 in Sent Items; Q219 (a), its new
/// EntryID in Deleted Items, 2026-12-15) - the only write that mailbox ever gets - and proves it went and nothing
/// else did.
/// <para>
/// <b>Why it is a test.</b> AGENTS.md, Mailbox Safety rules 1 and 8: an item is deleted only by the project's
/// tested helper code, run through the suite, never by hand. So the removal is
/// <see cref="LiveOutlookTestMailer.RemoveConfirmedLeftover"/>, whose decisions T1 pins
/// (<c>T1/ConfirmedLeftoverTests</c>) and whose purge <c>T2/LiveDeletedItemsPurgeTests</c> tries on the test
/// account first, and it runs inside a guarded collection: the count tripwire censuses the bystander before and
/// after it. Deleted Items is a folder the census counts and never fails a departure from, so the purge's own
/// read-back is the proof there: no row left with the item's subject, and the folder one item lighter.
/// </para>
/// <para>
/// <b>Never in a derived filter.</b> It declares <see cref="LiveRunFilters.ConfirmedLeftover"/>, which the
/// Exchange VM's run filter leaves out, and <c>CachedExchange</c>, which the PST guests' filters leave out; it
/// does not carry <c>Writes=Nothing</c>, so the read-only Exchange filter never selects it either. It runs only
/// when named: <c>-Filter 'Category=Live&amp;Requires=ConfirmedLeftover'</c> on the Exchange VM's runner. A second
/// run finds nothing, writes nothing, and passes on the same read-back proof.
/// </para>
/// <para>
/// Content-free (S4): counts, the pinned subject - test data the live tier once wrote - and the first twelve
/// characters of the pin's hash; never another item's subject or id.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveConfirmedLeftoverTests
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveConfirmedLeftoverTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "CachedExchange")]
    [Trait("Requires", "ConfirmedLeftover")]
    public void TheConfirmedLeftover_LeavesTheBystander_AndNoTaggedItemIsLeftThere()
    {
        LiveTestSettings settings = _fixture.Settings;
        ConfirmedLeftover leftover = ConfirmedLeftover.Q138;
        string? refusal = leftover.RefusalFor(
            settings.MachineProfile, settings.BystanderStoreDisplayNames, settings.TestHubStoreDisplayName,
            settings.BystanderStoreDisplayNames.FirstOrDefault() ?? string.Empty);
        Assert.True(refusal == null, refusal);
        string bystander = settings.BystanderStoreDisplayNames[0];

        int before = LiveArtifactSweep.CountTagged(settings, bystander);
        _output.WriteLine("bystander before: " + before.ToString(CultureInfo.InvariantCulture)
            + " tagged item(s) in the folders the sweep covers");

        DeletedItemsPurge removal = LiveOutlookTestMailer.RemoveConfirmedLeftover(settings, bystander, leftover);
        _output.WriteLine(removal.Describe(leftover));

        int after = LiveArtifactSweep.CountTagged(settings, bystander);
        _output.WriteLine("bystander after: " + after.ToString(CultureInfo.InvariantCulture)
            + " tagged item(s) in the folders the sweep covers");

        Assert.True(removal.Gone, "the confirmed leftover does not read back gone from Deleted Items: " + removal.Describe(leftover));
        Assert.True(removal.OtherTagged == 0, removal.OtherTagged.ToString(CultureInfo.InvariantCulture)
            + " other tagged item(s) are in the bystander's Deleted Items - none was confirmed, so none was touched; they are the maintainer's to decide.");
        Assert.True(after == 0, after.ToString(CultureInfo.InvariantCulture)
            + " tagged item(s) are still in the bystander after the removal - nothing but the confirmed one is ever removed there.");
        if (removal.Purged)
        {
            Assert.True(before == after + 1, "the removal took " + (before - after).ToString(CultureInfo.InvariantCulture)
                + " tagged item(s) out of the bystander's sweep folders, where it must take exactly one.");
        }
    }
}
