// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Every way a call ends before Outlook had it, because Outlook or its COM host was not ready. Nothing was changed.</summary>
internal static class NotReadyFailures
{
    /// <summary>The names <see cref="Create"/> knows.</summary>
    public static TheoryData<string> Names => new()
    {
        nameof(OutlookBusyException),
        nameof(OutlookNotRespondingException),
        nameof(ComHostStartingException),
        nameof(ComHostUnresponsiveException),
        nameof(ComHostUnavailableException),
    };

    internal static Exception Create(string name) => name switch
    {
        nameof(OutlookBusyException) => new OutlookBusyException("TryUpdateDraft", null, 5_000),
        nameof(OutlookNotRespondingException) => new OutlookNotRespondingException("Outlook is not responding.", 30),
        nameof(ComHostStartingException) => new ComHostStartingException(10, "it was just started"),
        nameof(ComHostUnresponsiveException) => new ComHostUnresponsiveException("its window is hung", 30),
        nameof(ComHostUnavailableException) => new ComHostUnavailableException("The Outlook COM host could not be started."),
        _ => throw new ArgumentOutOfRangeException(nameof(name), name, "no such failure"),
    };
}
