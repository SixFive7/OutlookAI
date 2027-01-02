// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Why a folder of the census was counted and not listed item by item. The tripwire's message names the reason. It is read
/// when somebody thinks that mail has just been deleted, and a wrong cause would send them to the wrong remedy.
/// </summary>
public enum CensusCountReason
{
    /// <summary>Not counted: the folder was listed item by item. <see cref="FolderCensus.CountOnly"/> refuses it.</summary>
    Walked = 0,

    /// <summary>The plan lists nothing: the census of the test mailbox.</summary>
    PlanIsCountOnly,

    /// <summary>
    /// A folder that Outlook empties by itself (Deleted Items, Junk Email, the Sync Issues folders). An item that leaves it
    /// is never a failure, so a list would be wasted.
    /// </summary>
    SelfPruningFolder,

    /// <summary>The folder holds more items than one folder may have listed.</summary>
    AbovePerFolderLimit,

    /// <summary>The folders before it used up the store's budget of items.</summary>
    StoreItemBudgetSpent,

    /// <summary>The census after the run, of a folder that was not listed before it: there is nothing to compare item by item.</summary>
    NotIdentifiedAtBaseline,

    /// <summary>The time for listing this store ran out before the folder was reached.</summary>
    IdentityClockExpired,

    /// <summary>
    /// The listing was given up: a COM call failed, a column was missing, a row had no EntryID, an EntryID came twice, or
    /// the count changed meanwhile.
    /// </summary>
    TableUnusable,
}

/// <summary>
/// How strong the two readings of a folder were, and what a failure may say about them.
/// <para>
/// Each census decides for itself whether it lists a folder or counts it. Time, a folder that grew or one failed COM call
/// can turn a folder that was listed before the run into one that is only counted after it. The count cannot see that a mail
/// was only filed elsewhere, and misses a deletion that an arrival hides. So the same mailbox can read as "filed" one time
/// and as "items lost" the next, with nothing changed in it. A message about such a folder says that its second reading was
/// the weaker one.
/// </para>
/// <para>
/// It is not a failure by itself: that would fail a run over a slow folder. Two censuses in, a sentence out, so T1 holds it
/// without a mailbox.
/// </para>
/// </summary>
public static class CensusReadingStrength
{
    /// <summary>True when the folder was listed before the run and only counted after it. Only that direction changes a verdict.</summary>
    public static bool Degraded(FolderCensus baseline, FolderCensus postRun)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(postRun);
        return baseline.HasIdentities && !postRun.HasIdentities;
    }

    /// <summary>
    /// The sentence a verdict by count carries: which reading was the weak one and why. It starts with a space, so that it
    /// can follow another sentence.
    /// </summary>
    public static string Explain(FolderCensus baseline, FolderCensus postRun)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(postRun);

        if (Degraded(baseline, postRun))
        {
            // The one case in which the comparison itself is in doubt, so it is said in full.
            return " The reading of this folder after the run was weaker than the one before it, which"
                + " identified it item by item (" + Describe(postRun.CountReason) + "), so this"
                + " verdict comes from the count rule for a folder the census could have judged"
                + " properly. The same mailbox state can read as a loss on one pass and as filed"
                + " on another for this reason alone - re-read this folder before concluding"
                + " anything.";
        }

        if (!baseline.HasIdentities && postRun.HasIdentities)
        {
            // No doubt about the comparison: it is by count, whatever this census managed.
            return " The reading before the run was the weaker of the two ("
                + Describe(baseline.CountReason) + "), so the comparison is by count whatever this"
                + " pass managed.";
        }

        if (baseline.CountReason == postRun.CountReason)
        {
            return " Both readings were counts (" + Describe(baseline.CountReason) + ").";
        }

        return " Both readings were counts (baseline: " + Describe(baseline.CountReason)
            + "; after the run: " + Describe(postRun.CountReason) + ").";
    }

    /// <summary>One reason, in words a reader can act on.</summary>
    public static string Describe(CensusCountReason reason)
    {
        return reason switch
        {
            CensusCountReason.Walked => "this folder was walked item by item",
            CensusCountReason.PlanIsCountOnly => "this store is censused by count only",
            CensusCountReason.SelfPruningFolder => "a self-pruning folder is never walked",
            CensusCountReason.AbovePerFolderLimit => "folder above the per-folder identity limit",
            CensusCountReason.StoreItemBudgetSpent => "the store's identity item budget was already spent",
            CensusCountReason.NotIdentifiedAtBaseline => "the baseline did not identify this folder",
            CensusCountReason.IdentityClockExpired => "the time for listing items was used up",
            CensusCountReason.TableUnusable => "the folder's table could not be read for this pass",
            _ => "reason not recorded",
        };
    }
}
