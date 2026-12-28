using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;

namespace OutlookAI.McpServer.Tests;

/// <summary>The Windows Search service for a repair that restarts it: it notes that it was asked, and what comes of it is the test's to say.</summary>
internal sealed class WindowsSearchServiceInMemory : IWindowsSearchService
{
    internal bool? Disabled { get; set; } = false;

    internal ServiceRestart Comes { get; set; } = ServiceRestart.Restarted;

    /// <summary>Windows' own word on what went wrong.</summary>
    internal string? Detail { get; set; }

    internal int Restarts { get; private set; }

    /// <summary>What happens while it restarts.</summary>
    internal Action? WhileItRestarts { get; set; }

    public bool? IsDisabled() => Disabled;

    public ServiceRestart Restart(out string? detail)
    {
        Restarts++;
        WhileItRestarts?.Invoke();
        detail = Detail;
        return Comes;
    }
}

/// <summary>The accounts whose offline period was changed and that wait for a restart of Outlook, in memory.</summary>
internal sealed class OfflinePeriodChangesInMemory : IOfflinePeriodChanges
{
    internal List<string> Noted { get; } = new();

    /// <summary>Why nothing can be noted; null when it can.</summary>
    internal string? RefusedBecause { get; set; }

    /// <summary>What there was to see when a change was noted.</summary>
    internal Action? WhenNoted { get; set; }

    public void Note(string accountAddress)
    {
        if (RefusedBecause != null)
        {
            throw new UnauthorizedAccessException(RefusedBecause);
        }

        WhenNoted?.Invoke();
        Noted.Add(accountAddress);
    }

    public IReadOnlyCollection<string> NotTakenOver() => Noted;

    internal void OutlookIsRestarted() => Noted.Clear();
}
