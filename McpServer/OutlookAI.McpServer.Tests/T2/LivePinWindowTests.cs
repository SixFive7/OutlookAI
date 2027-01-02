// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Connecting to Outlook makes no hidden window that keeps Outlook running, and every session stands in the per-user
/// session registry while it is attached.
/// <para>
/// Such a window (a lifetime pin) is made only when a draft needs one; the sessions share it through the registry, and
/// the last session out closes it. A pin made at connect can be left behind: by a session that attached while Outlook
/// was starting, or by one whose COM host was killed. It then keeps an OUTLOOK.EXE without a window running after
/// Application.Quit() and after the person closed Outlook's window (seen with Office LTSC 2024, 16.0.17932.20996).
/// </para>
/// <para>
/// Two sessions in one process show it, in whatever state Outlook is: the fixture's, which brings Outlook up, and a
/// second one. The second makes no pin, the Explorers are the same before, during and after it, and it is in the
/// registry while it is connected and not after. The test only reads.
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LivePinWindowTests
{
    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LivePinWindowTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    public void AConnect_MakesNoPin_JoinsTheRegistry_AndLeavesTheExplorersAsTheyWere()
    {
        // The fixture's own session brings Outlook up when none runs, as for every test of this collection. It makes no pin.
        Assert.True(_fixture.Service.ListAccounts().Accounts.Count > 0, "the fixture's session reached no account");

        ExplorerWindowReading? before = LiveOutlookTestMailer.ReadExplorerWindows();
        _output.WriteLine("before: " + (before?.Describe() ?? "unreadable"));
        Assert.True(before != null, "Outlook's Explorers could not be read before the second session connected");

        bool pinned;
        bool startedOutlook;
        int? during;
        string? key;
        bool registeredWhileConnected;
        using (OutlookComSession second = OutlookComSession.Connect(allowStartingOutlook: false))
        {
            pinned = second.ComposeSurfacePinned;
            startedOutlook = second.StartedOutlook;
            during = LiveOutlookTestMailer.CountExplorers();
            key = second.RegistryKey;
            SessionRegistryState? state = OutlookSessionRegistry.Default.TryRead();
            registeredWhileConnected = key != null && state != null && state.Sessions.Any(s => s.Key == key);
            _output.WriteLine("second session: registry access " + (second.LastRegistryAccess ?? "none") + ", key " + (key ?? "none"));
        }

        ExplorerWindowReading? after = LiveOutlookTestMailer.ReadExplorerWindows();
        SessionRegistryState? afterState = OutlookSessionRegistry.Default.TryRead();
        bool registeredAfter = key != null && afterState != null && afterState.Sessions.Any(s => s.Key == key);
        _output.WriteLine(string.Format(
            CultureInfo.InvariantCulture,
            "second session: pinned={0} startedOutlook={1}; Explorers while it was connected: {2}",
            pinned,
            startedOutlook,
            during?.ToString(CultureInfo.InvariantCulture) ?? "unreadable"));
        _output.WriteLine("after it ended: " + (after?.Describe() ?? "unreadable"));

        Assert.False(startedOutlook, "the second session claims to have started an Outlook that was already running");
        Assert.False(
            pinned,
            "Q175 (b): a connect must not make a lifetime pin - only a draft that needs one does. A pin made at connect "
            + "by a session that did not start Outlook is the Q118 leak: it kept a window-less OUTLOOK.EXE running past "
            + "Application.Quit().");
        Assert.Equal(before!.Explorers, during);
        Assert.True(after != null, "Outlook's Explorers could not be read after the second session ended");
        Assert.Equal(before.Explorers, after!.Explorers);
        Assert.Equal(before.Hidden, after.Hidden);
        Assert.True(key != null, "Q118 (a): the second session did not join the session registry (its Outlook process was not found)");
        Assert.True(registeredWhileConnected, "Q118 (a): the second session is not in the session registry while it is connected");
        Assert.False(registeredAfter, "Q118 (a): the second session is still in the session registry after it ended");
    }
}

/// <summary>
/// One reading of Outlook's Explorers by <see cref="LiveOutlookTestMailer.ReadExplorerWindows"/>: how many there are,
/// how many with a visible, a hidden and an unreadable window, and what <c>ActiveExplorer()</c> returned.
/// </summary>
public sealed record ExplorerWindowReading(int Explorers, int Visible, int Hidden, int Unknown, bool ActiveIsNull, bool? ActiveVisible)
{
    public string Describe()
    {
        string active = ActiveIsNull ? "null" : ActiveVisible switch
        {
            true => "a visible Explorer",
            false => "a HIDDEN Explorer",
            _ => "an Explorer whose window could not be read",
        };
        return string.Format(
            CultureInfo.InvariantCulture,
            "Explorers {0} (visible {1}, hidden {2}, unreadable {3}); ActiveExplorer(): {4}",
            Explorers,
            Visible,
            Hidden,
            Unknown,
            active);
    }
}
