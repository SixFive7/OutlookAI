// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services.SearchFixes;

namespace OutlookAI.McpServer.Tests;

/// <summary>The Windows Search service for a repair that restarts it: it notes what it was asked, and what comes of it is the test's to say.</summary>
internal sealed class WindowsSearchServiceInMemory : IWindowsSearchService
{
    /// <summary>Whether a service that does not run starts when Windows Search is asked something.</summary>
    internal bool StartsWhenAsked { get; set; }

    internal ServiceRestart Comes { get; set; } = ServiceRestart.Restarted;

    /// <summary>Windows' own word on what went wrong.</summary>
    internal string? Detail { get; set; }

    /// <summary>The services that depend on it and stay behind.</summary>
    internal string[] StillStopped { get; set; } = Array.Empty<string>();

    /// <summary>How often it was started by asking.</summary>
    internal int Asked { get; private set; }

    /// <summary>How often it was restarted, which on a PC shows the prompt for administrator rights.</summary>
    internal int Restarts { get; private set; }

    /// <summary>In how many of those it was stopped first.</summary>
    internal int Stops { get; private set; }

    /// <summary>What becomes of Windows Search when it is started, either way.</summary>
    internal Action? WhenItStarts { get; set; }

    public bool StartByAsking()
    {
        Asked++;
        if (StartsWhenAsked)
        {
            WhenItStarts?.Invoke();
        }

        return StartsWhenAsked;
    }

    public ServiceRestartResult Restart(bool stopFirst)
    {
        Restarts++;
        Stops += stopFirst ? 1 : 0;
        WhenItStarts?.Invoke();
        return new ServiceRestartResult(Comes, Detail, StillStopped);
    }
}

/// <summary>The registry with the notes on the accounts' offline periods, by the account's address.</summary>
internal sealed class OfflinePeriodNotesInMemory : FakeRegistry
{
    internal OfflinePeriodNotesInMemory()
    {
        RefusesRead = (_, _) => ReadRefusedBecause == null ? null : new UnauthorizedAccessException(ReadRefusedBecause);
        RefusesWrite = (_, _) => WriteRefusedBecause == null ? null : new UnauthorizedAccessException(WriteRefusedBecause);
        BeforeWrite = () => WhenWritten?.Invoke();
    }

    /// <summary>What is noted now.</summary>
    internal IReadOnlyDictionary<string, string> Notes => AddressesUnder(OfflinePeriodHistory.KeyPath)
        .Select(address => address.Substring(OfflinePeriodHistory.KeyPath.Length + 1))
        .ToDictionary(account => account, Note, StringComparer.OrdinalIgnoreCase);

    /// <summary>Why nothing can be written; null when it can.</summary>
    internal string? WriteRefusedBecause { get; set; }

    /// <summary>Why nothing can be read; null when it can.</summary>
    internal string? ReadRefusedBecause { get; set; }

    /// <summary>What there was to see when a note was written.</summary>
    internal Action? WhenWritten { get; set; }

    private string Note(string account) => (string)Get(OfflinePeriodHistory.KeyPath, account)!;
}
