// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pure health-report mapping logic (Phase 7): WSearch start-mode naming and the
/// tuning-state reader (fed by a fabricated value getter here; production feeds it
/// from HKCU\Software\OutlookAI\Tuning - registry layout per v3.MD section 0.8
/// Phase-6 fact 5).
/// </summary>
public sealed class HealthReportingTests
{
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
    /// Q128: the values Windows refused the add-in's reconcile for lack of rights - under Q128 the
    /// five Cached Mode values it then wrote under HKCU\Software\Policies, on a NOT elevated Outlook;
    /// since Q145 (a), which writes only the user's own settings, normally none - reach outlook_health
    /// as tuning.needsAdministrator, ';'-joined as the add-in wrote them, and null when there are
    /// none. The reconcile still finished, so lastReconcileUtc is set.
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
        // Machine-state agnostic: on a machine without the add-in the key is absent
        // (Managed=false); with it, Managed=true and the toggles have values. Either
        // way the read must be exception-free (health always produces a report).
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
        // CI-safe smoke of the impure probes: values are machine-dependent, absence of
        // exceptions is the contract.
        _ = HealthReporting.TryReadWSearchStartValue();
        _ = HealthReporting.TryIsProcessRunning("SearchIndexer");
        _ = HealthReporting.TryGetOutlookVersion();

        // SF-3 headless probe (soak fix 2026-07-23): null exactly when no OUTLOOK.EXE
        // exists. Sampled before AND after to keep the assert race-free on a machine
        // where Outlook starts/stops mid-suite.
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

            // The probe must not have APPENDED anything - it only opens the handle.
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
