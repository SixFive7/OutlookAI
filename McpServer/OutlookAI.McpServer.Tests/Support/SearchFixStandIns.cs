// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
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

    public ServiceRestartResult Restart()
    {
        Restarts++;
        WhenItStarts?.Invoke();
        return new ServiceRestartResult(Comes, Detail, StillStopped);
    }
}

/// <summary>The notes on the accounts' offline periods, in memory.</summary>
internal sealed class OfflinePeriodNotesInMemory : IOfflinePeriodNotes
{
    internal Dictionary<string, string> Notes { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Why nothing can be written; null when it can.</summary>
    internal string? WriteRefusedBecause { get; set; }

    /// <summary>Why nothing can be read; null when it can.</summary>
    internal string? ReadRefusedBecause { get; set; }

    /// <summary>What there was to see when a note was written.</summary>
    internal Action? WhenWritten { get; set; }

    public string? Read(string account) =>
        ReadRefusedBecause == null ? Notes.GetValueOrDefault(account) : throw new UnauthorizedAccessException(ReadRefusedBecause);

    public void Write(string account, string? note)
    {
        if (WriteRefusedBecause != null)
        {
            throw new UnauthorizedAccessException(WriteRefusedBecause);
        }

        WhenWritten?.Invoke();
        if (note == null)
        {
            Notes.Remove(account);
        }
        else
        {
            Notes[account] = note;
        }
    }
}
