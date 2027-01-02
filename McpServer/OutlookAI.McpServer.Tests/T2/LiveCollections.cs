// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The names of the xunit collections whose fixtures arm the guards of the live tests. A name that stood in two places could
/// be mistyped in one of them, and the count tripwire would then not know that collection: it learns from
/// <see cref="SuiteCollectionOrderer"/> which collections a run has, compares them with <see cref="All"/>, and looks at the
/// mailboxes once more after the last of them. T1 holds <see cref="All"/> to the collections that the assembly declares, so
/// a new one cannot stay outside the guards.
/// </summary>
public static class LiveCollections
{
    /// <summary>Searches straight against the index, and whether they find all that the mailbox holds.</summary>
    public const string Phase1 = "LivePhase1";

    /// <summary>Searches and reads through the product's service, health, and folder ids.</summary>
    public const string Phase2 = "LivePhase2";

    /// <summary>Searches in subject or text alone, show-me, and where Outlook itself searches.</summary>
    public const string Phase3 = "LivePhase3";

    /// <summary>Drafts: making, changing and discarding them, their signatures and files, and the task pane.</summary>
    public const string Phase4 = "LivePhase4";

    /// <summary>Sending: the confirm code, when it runs out, and what is refused.</summary>
    public const string Phase5 = "LivePhase5";

    /// <summary>Moving and archiving, and searches within a folder. Needs the hub's Archive folder.</summary>
    public const string MoveArchive = "LiveMoveArchive";

    /// <summary>manage_signature, through COM and over stdio.</summary>
    public const string SignatureManage = "LiveSignatureManage";

    /// <summary>
    /// The tests over stdio that start the built server themselves. They are a guarded collection, so that the mailboxes are
    /// counted around them too.
    /// </summary>
    public const string McpToolShape = "LiveMcpToolShape";

    /// <summary>Tests that end and start Outlook. <see cref="SuiteCollectionOrderer"/> puts them last.</summary>
    public const string Lifecycle = "LiveLifecycle";

    /// <summary>
    /// Measurements of how draft text is written, and other tests that end and start Outlook many times. They run only in a
    /// run that selects them alone (<see cref="Q149RunGate"/>); in any other run they report that they did not run.
    /// </summary>
    public const string ComposeSurface = "LiveComposeSurface";

    /// <summary>
    /// The repairs of a search that Windows Search refuses, each tried on a Windows Search that the test broke. They stop,
    /// freeze and restart it, so they run only in a run that selects them alone (<see cref="LiveTierRunPlan.SelectsOnly"/>);
    /// in any other run they report that they did not run.
    /// </summary>
    public const string SearchRepairs = "LiveSearchRepairs";

    /// <summary>
    /// Contacts: what Outlook does with them by itself (measured only in a run that selects this collection alone), and the
    /// contact tools.
    /// </summary>
    public const string Contacts = "LiveContacts";

    /// <summary>Every guarded collection. The order says nothing: <see cref="SuiteCollectionOrderer"/> decides it.</summary>
    public static IReadOnlyList<string> All { get; } = new[]
    {
        Phase1,
        Phase2,
        Phase3,
        Phase4,
        Phase5,
        MoveArchive,
        SignatureManage,
        McpToolShape,
        Lifecycle,
        ComposeSurface,
        SearchRepairs,
        Contacts,
    };

    /// <summary>True when <paramref name="collectionName"/> is a guarded collection.</summary>
    public static bool IsGuarded(string? collectionName)
    {
        return collectionName != null
            && All.Any(name => string.Equals(name, collectionName, StringComparison.Ordinal));
    }
}
