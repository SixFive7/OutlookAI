// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.RemediationTools;

/// <summary>
/// Operator console for the synthetic measurement corpus and the test guests' fixture populations.
/// Its commands build, check and remove them in a local .pst: the corpus is known volume to measure the
/// freshness sweep's budget against, the populations are the curated contents of a test guest's hub,
/// bystander and identity stores. It is not part of the product: the shipped MCP server has no tool that
/// deletes.
///
///   corpus-plan     --corpus-id ... --seed N --anchor yyyy-MM-dd --count N
///       Pure, no Outlook. Prints what the corpus would contain - per folder, per size class, per age
///       band, and how many items each measurement window selects.
///
///   corpus-probe    --store ... --allow-store ... --corpus-id ... --seed N --anchor ...
///                   [--population ...]
///       Settles two things by writing throwaway items and reading them back, and deletes every probe
///       it makes; it has no dry run. The first refusal ends it. Placement first: whether an item can be made to live in the folder the plan names
///       and appear in that folder's table, which is what the freshness sweep reads. Then dates, built
///       with the placement that verified: a date probed on an item filed in another folder cannot
///       tell a date that does not select from an item that is not there.
///
///   corpus-build    ... --count N --manifest &lt;path&gt; [--execute]
///       Creates the corpus. Resumable: it builds the ordinals the manifest does not record yet.
///
///   --population hub|bystander|identity, on any corpus verb
///       Builds a curated fixture population (CorpusPopulation) for a test guest's hub, bystander or
///       identity store in place of the measurement corpus. Same generator, guards, tag, manifest and
///       teardown, plus senders, recipients, attachments, conversations and subfolders, each proved by
///       a probe before the build and read back after it. The kind fixes the item count. Even
///       corpus-plan needs --store, because the population is addressed to the store's owner.
///       --all-kinds gives the hub or bystander its appointments, contacts and tasks, as on the
///       indexed guest; it is part of the shape key, so every verb that reads such a manifest needs it.
///
///   corpus-census   --store ... --allow-store ... --corpus-id ... --count N [--manifest ...]
///       Read-only. Says whether the corpus in the store is the one the plan describes: right count,
///       right folders, one copy each, nothing stranded in Drafts or the Outbox. A build runs this on
///       itself and fails if it is not clean.
///
///   corpus-verify   --corpus-id ... --seed N --anchor ... --count N --manifest ... [--window N]
///       Pure, no Outlook. Says whether the corpus can still answer the questions it exists for. A
///       corpus anchored on a fixed date stops filling the narrow measurement windows within weeks,
///       and a test that asks about an empty window still passes.
///
///   corpus-indexed  --population ... --store ... --corpus-id ... --seed N --anchor ...
///                   [--manifest ...] [--wait-seconds N]
///       Read-only, no Outlook: asks the Windows Search index whether every item of a population has a
///       row, waiting up to --wait-seconds for the indexer. Exit 0 only when all do. The hub rebuild of
///       a live run waits on it.
///
///   corpus-teardown --store ... --allow-store ... --corpus-id ... --manifest ... [--execute]
///       Removes exactly what the manifest records, by EntryID allowlist and subject tag.
///
///   corpus-reindex  ... --manifest &lt;path&gt; [--execute]
///       Recovery: rebuilds a manifest by scanning the store, which it only reads.
///
/// Every command that opens a store refuses one the caller did not name on --allow-store, one that four
/// independent COM facts do not agree is a local .pst, and any profile that has mail accounts. The last
/// has no override: a build makes unsent items in bulk, some can end in the store's Outbox, and only a
/// profile that cannot send keeps them from going out.
/// </summary>
internal static class Program
{
    /// <summary>
    /// Exit code for the one failure a caller must not retry at once: a run on the STA thread was given up and
    /// the thread did not acknowledge the stop, so a COM session may still be writing to the store until this
    /// process exits. Every other failure exits 1.
    /// </summary>
    internal const int AbandonedStaSessionExitCode = 3;

    private static int Main(string[] args)
    {
        // The numbers printed here are saved and compared with another machine's run. Under the machine's own
        // culture a Dutch one writes 426.407.429 where an English one writes 426,407,429. Setting the culture
        // once holds for every line, and it makes the option parser's int.Parse invariant too.
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

        try
        {
            if (args.Length == 0)
            {
                PrintUsage();
                return 1;
            }

            // The corpus commands have their own option parser: --allow-store can be repeated, and that list is
            // the guard that decides whether tens of thousands of items may be written into a mailbox.
            string command = args[0].ToLowerInvariant();
            if (!command.StartsWith("corpus-", StringComparison.Ordinal))
            {
                return Fail($"Unknown command '{args[0]}'.");
            }

            CorpusOptions corpus = CorpusOptions.Parse(args.Skip(1));
            return command switch
            {
                "corpus-plan" => CorpusCommands.RunPlan(corpus, Console.Out),
                "corpus-probe" => CorpusCommands.RunProbe(corpus, Console.Out),
                "corpus-build" => CorpusCommands.RunBuild(corpus, Console.Out),
                "corpus-census" => CorpusCommands.RunCensus(corpus, Console.Out),
                "corpus-verify" => CorpusCommands.RunVerify(corpus, Console.Out),
                "corpus-teardown" => CorpusCommands.RunTeardown(corpus, Console.Out),
                "corpus-reindex" => CorpusCommands.RunReindex(corpus, Console.Out),
                "corpus-indexed" => CorpusCommands.RunIndexed(corpus, Console.Out),
                _ => Fail($"Unknown command '{args[0]}'."),
            };
        }
        catch (ComStaTimeoutException ex)
        {
            // Its own exit code when the STA thread did not stop: "this failed" invites a re-run, and a re-run
            // while the first session may still be writing is two writers on one store.
            Console.Error.WriteLine($"FATAL: {ToolFailure.Describe(ex)}");
            return ex.Acknowledged ? 1 : AbandonedStaSessionExitCode;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"FATAL: {ToolFailure.Describe(ex)}");
            return 1;
        }
    }

    private static int Fail(string message)
    {
        Console.Error.WriteLine($"ERROR: {message}");
        return 1;
    }


    private static void PrintUsage()
    {
        Console.WriteLine("OutlookAI.RemediationTools - the measurement corpus and the test guests' fixture populations (see Program.cs).");
        Console.WriteLine("Measurement corpus: corpus-plan | corpus-probe | corpus-build | corpus-census");
        Console.WriteLine("                    corpus-verify | corpus-teardown | corpus-reindex | corpus-indexed");
        Console.WriteLine("Common:   --corpus-id <id> --seed <n> --anchor <yyyy-MM-dd>   [--execute]  corpus-probe writes without it");
        Console.WriteLine("Target:   --store <display name> --allow-store <display name> (repeatable; a local .pst only)");
        Console.WriteLine("Target:   the profile must have NO mail accounts (no override - see Program.cs)");
        Console.WriteLine("Build:    --count <n> --manifest <path> [--progress-every <n>]");
        Console.WriteLine("Fixture:  --population hub|bystander|identity   a curated test-guest population, not the corpus:");
        Console.WriteLine("          its count is fixed (--count optional), --store is required even by corpus-plan,");
        Console.WriteLine("          and every verb that reads its manifest needs the same --population");
        Console.WriteLine("          [--all-kinds]  the hub or bystander WITH appointments, contacts and tasks - the indexed guest's");
        Console.WriteLine("          populations: contacts undated in the index, appointments and tasks dated at planned instants");
        Console.WriteLine("          older than every mail item; part of the shape, so every verb on such a manifest needs it too");
        Console.WriteLine("Indexed:  corpus-indexed --population ... [--manifest <path>] [--wait-seconds <n>]   (read-only, no Outlook)");
        Console.WriteLine("Verify:   --count <n> --manifest <path> [--window <days> (repeatable)]   (pure - no Outlook)");
        Console.WriteLine("Stale:    rebuild - corpus-teardown --execute (or delete the .pst), then corpus-build");
        Console.WriteLine($"Tags:     corpus items carry {CorpusPlan.SubjectTag}, NOT the live tier's artifact tag");
        Console.WriteLine($"Bounds:   cold start {ComStaBudget.Format(ComStaBudget.DefaultStartup)} "
            + $"({ComStaBudget.StartupVariable}), work silence per command ({ComStaBudget.WorkVariable});"
            + " milliseconds, 0 removes the bound");
        Console.WriteLine($"Exit:     0 ok, 1 failed, {AbandonedStaSessionExitCode} an abandoned COM session may still "
            + "be writing - do NOT re-run until this process has exited");
    }
}
