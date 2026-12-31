// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// One mailbox in the index, for the suites about the store list and the folder tools. It has no counts, so a search over it is
/// refused: <see cref="SearchWorld"/> is for those.
/// </summary>
internal static class AliceMailbox
{
    /// <summary>The mailbox's store display name.</summary>
    public const string Store = "alice@example.com";

    /// <summary>The URL prefix the index files the mailbox's rows under.</summary>
    public const string StorePrefix = "mapi16://{S-1-5-21-1111111111-2222222222-3333333333-1001}/" + Store + "($deadbeef)";

    /// <summary>When the newest mail in the index came in.</summary>
    public static readonly DateTime Frontier = new(2026, 8, 18, 9, 30, 0, DateTimeKind.Utc);

    /// <summary>The index of the mailbox, answering both probes for whatever they name.</summary>
    public static StubIndexClient Index() => new(new[] { StorePrefix }, Frontier, everyScope: true);
}
