// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What outlook_health says of this PC: the start mode of Windows Search, and the state of the Outlook settings the add-in
/// manages, which it reads from HKCU\Software\OutlookAI\Tuning (the value names are in <c>AddInServerContract</c>). Here the
/// values are handed in.
/// </summary>
public sealed class HealthReportingTests
{
    /// <summary>An AI that is asked whether OutlookAI is up to date finds the version nowhere else: an app does not show it the server's.</summary>
    [Fact]
    public void TheReport_SaysWhichVersionOfOutlookAIAnswers()
    {
        string version = typeof(OutlookTools).Assembly.GetName().Version!.ToString();

        Assert.StartsWith(
            "{\"status\":\"ok\",\"version\":\"" + version + "\"", JsonSerializer.Serialize(new HealthOutcome(), OutlookTools.Json), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(2, "automatic")]
    [InlineData(3, "manual")]
    [InlineData(4, "disabled")]
    [InlineData(null, "unknown")]
    [InlineData(1, "other(1)")]
    [InlineData(0, "other(0)")]
    public void DescribeServiceStartMode_MapsRegistryValues(int? start, string expected)
    {
        Assert.Equal(expected, HealthReporting.DescribeServiceStartMode(start));
    }

    /// <summary>A problem makes the status "degraded", and these stay until the server ends.</summary>
    [Theory]
    [InlineData("ready", false, false)]
    [InlineData("none", false, false)]
    [InlineData("faulted", false, true)]
    [InlineData("ready", true, true)]
    public void WhatHappenedToTheHelper_IsAProblemOnlyWhileItHasFailedOrDoesNotAnswer(string state, bool unresponsive, bool isProblem)
    {
        List<string> problems = new();
        List<string> advice = new();
        MailService.DescribeHelper(
            new ComHostDiagnostics(
                "child-process", state, restartCount: 1, lastFailure: "'GetAccounts' had no answer", unresponsive: unresponsive,
                frameLimitBytes: 64 * 1024 * 1024, framesRefusedTooLarge: 2),
            problems, advice);

        Assert.Empty(isProblem ? advice : problems);
        Assert.Collection(
            isProblem ? problems : advice,
            line => Assert.Contains("restarted 1 time(s)", line, StringComparison.Ordinal),
            line => Assert.EndsWith("last failed on: 'GetAccounts' had no answer", line, StringComparison.Ordinal),
            line => Assert.Contains("too large to pass on, 2 time(s) this session (limit 64 MB)", line, StringComparison.Ordinal));
    }

    [Fact]
    public void OfAHelperThatNothingHappenedTo_NothingIsSaid()
    {
        List<string> told = new();
        MailService.DescribeHelper(new ComHostDiagnostics("child-process", "ready"), told, told);
        Assert.Empty(told);
    }

    [Fact]
    public void ReadTuningState_NoInitializedValue_ReportsNotManaged()
    {
        TuningHealthView view = HealthReporting.ReadTuningState(_ => null);

        Assert.False(view.Managed);
        Assert.Null(view.Enabled);
        Assert.Null(view.RestartNeeded);
        Assert.Null(view.PolicyConflicts);
    }

    [Fact]
    public void ReadTuningState_InitializedZero_ReportsNotManaged()
    {
        TuningHealthView view = HealthReporting.ReadTuningState(
            name => name == "Initialized" ? 0 : (object?)1);

        Assert.False(view.Managed);
    }

    [Fact]
    public void ReadTuningState_FullState_MapsAllFields()
    {
        var values = new Dictionary<string, object?>
        {
            ["Initialized"] = 1,
            ["Enabled"] = 1,
            ["SearchEnabled"] = 1,
            ["CachingEnabled"] = 0,
            ["OstEnabled"] = 1,
            ["RestartNeeded"] = 1,
            ["PolicyConflicts"] = "caching.policy.SyncWindowSetting",
            ["LastReconcileUtc"] = "2026-07-23T00:00:00.0000000Z",
        };

        TuningHealthView view = HealthReporting.ReadTuningState(
            name => values.TryGetValue(name, out object? v) ? v : null);

        Assert.True(view.Managed);
        Assert.True(view.Enabled);
        Assert.True(view.SearchEnabled);
        Assert.False(view.CachingEnabled);
        Assert.True(view.OstEnabled);
        Assert.True(view.RestartNeeded);
        Assert.Equal("caching.policy.SyncWindowSetting", view.PolicyConflicts);
        Assert.Equal("2026-07-23T00:00:00.0000000Z", view.LastReconcileUtc);
    }

    [Fact]
    public void ReadTuningState_EmptyPolicyConflicts_ReportsNull()
    {
        TuningHealthView view = HealthReporting.ReadTuningState(name => name switch
        {
            "Initialized" => 1,
            "PolicyConflicts" => "",
            _ => (object?)1,
        });

        Assert.True(view.Managed);
        Assert.Null(view.PolicyConflicts);
    }

    /// <summary>
    /// The settings Windows did not let the add-in write, for lack of rights, reach outlook_health as tuning.needsAdministrator:
    /// joined by ';' as the add-in wrote them, and null when there are none. The add-in still finished its pass, so
    /// lastReconcileUtc is set.
    /// </summary>
    [Fact]
    public void ReadTuningState_NeedsAdministrator_IsReported_AndEmptyIsNull()
    {
        const string fivePolicyValues =
            "caching.policy.SyncWindowSetting;caching.policy.SyncWindowSettingDays;caching.policy.DownloadSharedFolders;" +
            "caching.policy.CacheOthersMail;caching.policy.DisableSyncSliderForSharedMailbox";
        TuningHealthView view = HealthReporting.ReadTuningState(name => name switch
        {
            "Initialized" => 1,
            "NeedsAdministrator" => fivePolicyValues,
            "LastReconcileUtc" => "2026-10-03T18:30:00.0000000Z",
            "PolicyConflicts" => "",
            _ => (object?)1,
        });

        Assert.Equal(fivePolicyValues, view.NeedsAdministrator);
        Assert.Equal("2026-10-03T18:30:00.0000000Z", view.LastReconcileUtc);
        Assert.Null(view.PolicyConflicts);

        TuningHealthView none = HealthReporting.ReadTuningState(name => name switch
        {
            "Initialized" => 1,
            "NeedsAdministrator" => "",
            _ => (object?)1,
        });
        Assert.Null(none.NeedsAdministrator);
        Assert.Null(HealthReporting.ReadTuningState(_ => null).NeedsAdministrator);
    }

    [Fact]
    public void ReadTuningStateFromRegistry_NeverThrows()
    {
        // The key is there on a machine with the add-in and absent without it. The report must come either way.
        TuningHealthView view = HealthReporting.ReadTuningStateFromRegistry();

        Assert.NotNull(view);
        if (view.Managed)
        {
            Assert.NotNull(view.Enabled);
        }
    }

    /// <summary>Outlook 2016 is the oldest version OutlookAI supports, and all newer ones carry the same first number.</summary>
    [Theory]
    [InlineData("15.0.5603.1000", true)]
    [InlineData("16.0.4266.1001", false)]
    [InlineData("16.0.17932.20884", false)]
    [InlineData("unreadable", false)]
    [InlineData(null, false)]
    public void AnOutlookOlderThan2016_IsReportedAsNotSupported_ByItsOwnVersion(string? version, bool reported)
    {
        string? problem = HealthReporting.UnsupportedOutlook(version);

        Assert.Equal(reported, problem != null);
        if (reported)
        {
            Assert.Contains(version!, problem, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void MachineProbes_NeverThrow()
    {
        // The values depend on the machine. What counts is that none of these throws.
        _ = HealthReporting.TryReadWSearchStartValue();
        _ = HealthReporting.TryIsProcessRunning("SearchIndexer");
        _ = HealthReporting.TryGetOutlookVersion();

        // Null exactly when no OUTLOOK.EXE runs. Asked before and after, because Outlook can start or stop in between.
        bool outlookBefore = HealthReporting.TryIsProcessRunning("OUTLOOK") == true;
        bool? headless = HealthReporting.TryGetOutlookHeadless();
        bool outlookAfter = HealthReporting.TryIsProcessRunning("OUTLOOK") == true;
        if (!outlookBefore && !outlookAfter)
        {
            Assert.Null(headless);
        }
        else if (outlookBefore && outlookAfter)
        {
            Assert.NotNull(headless);
        }

        string probeDir = Path.Combine(Path.GetTempPath(), "outlookai-health-probe-" + Guid.NewGuid().ToString("N"));
        try
        {
            bool writable = OutlookAI.Core.Audit.AuditLog.TryProbeWritable(probeDir, out string? error);
            Assert.True(writable);
            Assert.Null(error);

            // The probe only opens the file and writes nothing.
            Assert.Equal(0, new FileInfo(Path.Combine(probeDir, "audit.log")).Length);
        }
        finally
        {
            if (Directory.Exists(probeDir))
            {
                Directory.Delete(probeDir, recursive: true);
            }
        }
    }
}
