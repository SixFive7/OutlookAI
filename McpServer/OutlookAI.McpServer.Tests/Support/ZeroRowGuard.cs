using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// Whether a search's zero-row guard spoke: its advice holds the guard's own sentence, made by the product's
/// <see cref="FolderScopeResolver.DescribeUnresolvedFolder"/> from the folder and store the answer's scope
/// reports - the same request fields the guard passes it. So no test depends on that sentence's wording or
/// order (question 11 (b), 2026-12-16): only the T1 tests of the sentence itself read it. The one copy (Q154)
/// for the T1 coverage tests and the live folder-scope and folder-name tests.
/// </summary>
internal static class ZeroRowGuard
{
    /// <summary>
    /// The guard's sentence for <paramref name="outcome"/>'s scope, or null when the answer has no scope block -
    /// which it always has where the guard can speak: both need a folder scope with a requested folder.
    /// </summary>
    public static string? Sentence(SearchOutcome outcome)
    {
        ArgumentNullException.ThrowIfNull(outcome);
        return outcome.Scope == null
            ? null
            : FolderScopeResolver.DescribeUnresolvedFolder(outcome.Scope.Folder, outcome.Scope.Store ?? string.Empty);
    }

    /// <summary>True when <paramref name="outcome"/>'s advice holds the guard's sentence, exactly.</summary>
    public static bool Spoke(SearchOutcome outcome)
    {
        string? sentence = Sentence(outcome);
        return sentence != null && (outcome.Advice ?? Array.Empty<string>()).Contains(sentence, StringComparer.Ordinal);
    }
}
