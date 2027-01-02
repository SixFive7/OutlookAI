// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// No tool may create an Outlook window, except the ones that exist to show something and a draft with display=true.
/// Every other operation that reaches Outlook runs here, and the number of visible Outlook windows may not grow over it.
/// The count takes the window class of Outlook's own windows (rctrl_renwnd32), which leaves out its toasts and reminders.
/// It compares before with after, so it holds for an Outlook without a window and for one a person has open.
/// <para>
/// The read and thread checks need a hub hit that still opens, and a conversation on it. Without one
/// <see cref="LivePopulationCoverage"/> says so: a refusal on a Production profile, a <c>PROVED NOTHING:</c> line on a
/// Portable one. <c>T1/LiveEarlyReturnGuardTests</c> holds that.
/// </para>
/// </summary>
[Collection(LiveCollections.Lifecycle)]
[Trait("Category", "Live")]
public sealed class LiveHeadlessGuaranteeTests
{
    /// <summary>What the read and thread checks need, named as the Production refusal wraps it.</summary>
    internal const string OpenableHubHitPopulation =
        "a hit from a hub-scoped search that opens as a live item";

    /// <summary>What a reader of a PROVED NOTHING line about it is to do about it.</summary>
    internal const string OpenableHubHitRemedy =
        "The read and thread window-delta checks open one hit of a hub-scoped search. On a guest whose index does not hold "
        + "the hub that search is refused: run it on the indexed one (OutlookAI-Indexed). The hub is where every test "
        + "writes, so an index row can outlive the item it names. On a test guest the hub is the population Testbed/guest/Reset-HubPopulation.ps1 rebuilds at the start "
        + "of the run; on a working profile it is real mail.";

    /// <summary>What the thread check needs on top, named as the Production refusal wraps it.</summary>
    internal const string ConversationPopulation =
        "a conversation id on the hub item the read check opened";

    /// <summary>What a reader of a PROVED NOTHING line about it is to do about it.</summary>
    internal const string ConversationRemedy =
        "The thread window-delta check follows the conversation of the item the read check opened, and read returned "
        + "no conversation id for it, so there was no conversation to follow. Give the hub mail that belongs to a "
        + "conversation among its newest items, which is where a hub-scoped search of three looks.";

    private readonly LiveLifecycleFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveHeadlessGuaranteeTests(LiveLifecycleFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void NonShowMeOperations_NeverCreateAnOutlookWindow()
    {
        MailService service = _fixture.Service;
        string hub = _fixture.Hub;

        // The first call connects, and starts Outlook when it is off. That too may show no window.
        AccountsOutcome accounts = service.ListAccounts();
        Assert.True(accounts.Accounts.Count > 0);

        // Each operation is judged on the count right before it, so a window a person opens between two of them does not
        // fail the test. Only growth during one of them does.
        int baseline = CountVisibleOutlookWindows();
        _output.WriteLine($"baseline visible Outlook windows: {baseline}");

        AssertNoNewWindow(baseline, "list_accounts (repeat)", () => service.ListAccounts());
        AssertNoNewWindow(baseline, "list_folders", () => service.ListFolders(LiveIds.StoreId(service, hub)));
        AssertNoNewWindow(baseline, "outlook_health", () => service.Health());
        AssertNoNewWindow(baseline, "list_signatures", () => service.ListSignatures());

        SearchRequest newest = new() { StoreId = LiveIds.StoreId(service, hub), Top = 3, SnippetChars = 0 };
        IReadOnlyList<HitSummary> hits = AssertNoNewWindow(baseline, "search (hub-scoped, always-fresh)", () =>
        {
            if (LiveSearches.IndexHoldsTheHub(_fixture.Settings))
            {
                return service.SearchWhenReady(newest).Hits;
            }

            LiveSearches.AssertRefusedWithoutAnIndex(() => service.Search(newest), hub);
            return Array.Empty<HitSummary>();
        });

        // Any hub hit will do. An index row can outlive the item it names, and the hub is where every test writes, so the
        // hits are tried until one opens.
        ReadOutcome? read = null;
        foreach (HitSummary candidate in hits)
        {
            try
            {
                read = AssertNoNewWindow(
                    baseline, "read", () => service.Read(candidate.Id, maxBodyChars: 500, includeHeaders: false));
                break;
            }
            catch (InvalidOperationException ex)
            {
                _output.WriteLine($"hub hit not openable (stale index row), trying the next: {ex.Message}");
            }
        }

        _output.WriteLine($"hub search: {hits.Count} hit(s), {(read == null ? "none" : "one")} opened as a live item.");
        IReadOnlyList<ReadOutcome> opened = LivePopulationCoverage.Require(
            _fixture.Settings,
            read == null ? Array.Empty<ReadOutcome>() : new[] { read },
            OpenableHubHitPopulation,
            "the read and thread window-delta checks",
            OpenableHubHitRemedy,
            _output.WriteLine);
        if (opened.Count > 0)
        {
            IReadOnlyList<string> conversations = LivePopulationCoverage.Require(
                _fixture.Settings,
                opened[0].ConversationId == null ? Array.Empty<string>() : new[] { opened[0].ConversationId! },
                ConversationPopulation,
                "the thread window-delta check",
                ConversationRemedy,
                _output.WriteLine);
            if (conversations.Count > 0)
            {
                AssertNoNewWindow(baseline, "thread", () => LiveSearches.WhenReady(
                    code => service.Thread(conversations[0], id: null, storeId: LiveIds.StoreId(service, hub), top: 5, heldBackCode: code), Thread.Sleep));
            }
        }

        // A draft with display:false takes its signature from a window Outlook keeps hidden; no window may become
        // visible.
        string subject = $"{LiveOutlookTestMailer.SubjectTag} headless-guarantee {_fixture.RunMarker}";
        DraftOutcome draft = AssertNoNewWindow(baseline, "new_draft display:false", () => service.NewDraft(
            LiveStoreWriteGuard.Writable(hub, StoreWriteKind.Draft, "new_draft"), hub, cc: null, subject,
            "Agent-authored body of the window-delta check. " + _fixture.RunMarker, display: false));
        Assert.False(draft.Displayed);
        try
        {
            // The one read that needs no search, so that read is checked on every guest.
            AssertNoNewWindow(baseline, "read (the draft)", () => service.Read(draft.EntryId, maxBodyChars: 500, includeHeaders: false));

            Assert.Equal(hub, draft.Store, ignoreCase: true);
        }
        finally
        {
            // Until it stays at zero, not once: a draft just saved can appear in the folder seconds after a delete pass.
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
                hub, _fixture.RunMarker, window: TimeSpan.FromSeconds(60), stableFor: TimeSpan.FromSeconds(10));
        }

        _output.WriteLine("all non-show-me operations left the visible window count unchanged");
    }

    private T AssertNoNewWindow<T>(int _, string label, Func<T> operation)
    {
        int before = CountVisibleOutlookWindows();
        T result = operation();
        int after = CountVisibleOutlookWindows();
        _output.WriteLine($"{label}: visible windows {before} -> {after}");
        Assert.True(after <= before,
            $"'{label}' grew the visible Outlook window count {before} -> {after}");
        return result;
    }

    // ------------------------------------------------------------------ window probe

    private static int CountVisibleOutlookWindows()
    {
        HashSet<int> outlookPids = new();
        foreach (System.Diagnostics.Process p in System.Diagnostics.Process.GetProcessesByName("OUTLOOK"))
        {
            using (p)
            {
                outlookPids.Add(p.Id);
            }
        }

        if (outlookPids.Count == 0)
        {
            return 0;
        }

        int count = 0;
        NativeWindows.EnumWindows((hwnd, _) =>
        {
            if (!NativeWindows.IsWindowVisible(hwnd))
            {
                return true;
            }

            NativeWindows.GetWindowThreadProcessId(hwnd, out uint pid);
            if (!outlookPids.Contains((int)pid))
            {
                return true;
            }

            StringBuilder className = new(64);
            _ = NativeWindows.GetClassNameW(hwnd, className, className.Capacity);
            if (string.Equals(className.ToString(), "rctrl_renwnd32", StringComparison.Ordinal))
            {
                count++;
            }

            return true;
        }, IntPtr.Zero);
        return count;
    }
}
