using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state for the Q149 (d) measurement (<see cref="LiveCollections.ComposeSurface"/>): the settings, the
/// count tripwire's baseline (every guarded collection passes the funnel), the run marker every subject
/// carries, the EntryID allowlist, the Signatures-directory snapshot and its registry half (the measurement and
/// the hunt make test signatures: D38, Q147), the product's MailService for the cells that compare against it, and
/// the gate that keeps the whole measurement out of any run that did not select it alone.
/// <para>
/// Its teardown deletes what the run created by EntryID, runs the tested artifact sweep over every watched
/// store (so a narrowed run still PROVES zero tagged artifacts - the runner reads its lines), checks the
/// user's signatures are bit-identical and every signature setting as it was, says so in one line, and hands
/// the collection to the count tripwire.
/// </para>
/// </summary>
public sealed class LiveQ149Fixture : IDisposable
{
    private ITestOutputHelper? _output;
    private MailService? _service;
    private Q180StartObserver? _starts;

    public LiveQ149Fixture()
    {
        Settings = LiveTestSettings.Load();
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        ShouldRun = Q149RunGate.ShouldRun(LiveTierRunPlan.Current);
        Run = new Q149Run(Settings, "q9" + Guid.NewGuid().ToString("N").Substring(0, 14), line => _output?.WriteLine(line));
        SignatureSnapshot = SignatureDirectorySnapshot.Capture();
        SignatureRegistry = SignatureRegistrySnapshot.Capture();

        // Q180 (b): every start of Outlook while the measurement runs is logged, whoever causes it.
        _starts = ShouldRun ? new Q180StartObserver() : null;
    }

    public LiveTestSettings Settings { get; }

    public Q149Run Run { get; }

    /// <summary>Whether this run selected the measurement alone (<see cref="Q149RunGate"/>).</summary>
    public bool ShouldRun { get; }

    public SignatureDirectorySnapshot SignatureSnapshot { get; }

    /// <summary>Pre-collection snapshot of every signature setting in the registry (Q147: put back, or the run fails).</summary>
    public SignatureRegistrySnapshot SignatureRegistry { get; }

    /// <summary>The product's own service - created on first use, against whatever Outlook runs then.</summary>
    public MailService Service => _service ??= MailService.CreateDefault();

    /// <summary>
    /// Binds this test's output and says whether to run. A test the gate holds back writes one NOT RUN line
    /// and returns: a whole-tier run must not pay an hour of Outlook restarts for a measurement nobody asked for.
    /// </summary>
    public bool Begin(ITestOutputHelper output)
    {
        _output = output ?? throw new ArgumentNullException(nameof(output));
        if (!ShouldRun)
        {
            output.WriteLine(Q149RunGate.NotRunLine);
            return false;
        }

        output.WriteLine("q149: run marker " + Run.Marker + ", hub '" + Run.Hub + "'");
        return true;
    }

    /// <summary>Lets go of the product's session, so a window-less stage starts with no product client attached.</summary>
    public void ReleaseService()
    {
        _service?.Dispose();
        _service = null;
    }

    public void Dispose()
    {
        try
        {
            if (ShouldRun)
            {
                Teardown();
            }
        }
        finally
        {
            _starts?.Dispose();
            if (_starts != null)
            {
                Console.WriteLine("q149: Q180 observer logged " + _starts.Starts + " start(s) of Outlook");
            }

            ReleaseService();
            try
            {
                // D38 and Q147: the files outside the test prefix bit-identical, and every signature setting as it
                // was - the registry checked even when the files are not. The line says both held.
                try
                {
                    SignatureSnapshot.VerifyRealSignaturesUntouched();
                }
                finally
                {
                    SignatureRegistry.VerifySettingsUntouched();
                }

                Console.WriteLine("q149: signature guard held - the Signatures folder outside '" + SignatureCatalog.TestSignaturePrefix
                    + "' bit-identical and every signature setting in the registry as before the collection");
            }
            finally
            {
                LiveStoreCountTripwire.CollectionFinished(LiveCollections.ComposeSurface);
            }
        }
    }

    private void Teardown()
    {
        _output = null;

        // Outlook in whatever state the last cell left it - the helpers below attach to it, or start it.
        int startsBefore = _starts?.Starts ?? 0;

        // After a crash, where each item this run recorded is before its delete and after it, and where each draft the
        // hunt's loop made is (stream K2, point 6): four crashes on one guest deleted the run's source by its EntryID and
        // the census right after found it in no folder's table, though on 2026-12-16 the source opened by its EntryID in
        // Deleted Items. The census comes first, to say whether the tables listed the source before its delete. The
        // restarted Outlook never opened the loop's drafts, so one that opens is in the store, not in Outlook's memory.
        // Read-only, by EntryID; no subject and no EntryID is written.
        if (startsBefore > 0)
        {
            Census("before the delete by EntryID");
            Whereabouts("before the delete by EntryID");
            LoopDraftWhereabouts("before the delete by EntryID");
        }

        int deleted = Q149Drafts.DeleteCreated(Run);
        Console.WriteLine("q149: deleted " + deleted + " of the " + Run.Created.Count + " item(s) this run recorded, by EntryID"
            + " (Outlook started " + startsBefore + " time(s) in the collection before it, " + (_starts?.Starts ?? 0) + " after)");
        if (startsBefore > 0)
        {
            Whereabouts("after the delete by EntryID");
        }

        // The census before the sweep (stream K2; the coordinator's design of 2026-12-16): what the hub's sweep folders
        // hold, tagged by an ordinal look at every subject and by the sweep's own restriction, and when the newest was
        // made - counts and times only. After a crash it says whether the sweep sees every tagged item the store holds,
        // and which of a hunt's drafts the store still has. It reads, never deletes, and never stops the sweep.
        Census("before the sweep");
        if (startsBefore > 0)
        {
            WholeStore("before the sweep");
        }

        // The tested sweep, over the count tripwire's own watched set: purge only where the allowlist permits a
        // delete, count everywhere, and fail on anything left. Its lines are what the guest runner reads to call
        // zero artifacts PROVEN for this narrowed run.
        Sweep();

        // AFTER A CRASH, LOOKED AT AGAIN. The store can change from one Outlook to the next after a crash: the unindexed
        // baseline of 2026-12-16 found the source by its EntryID and deleted it, and the census right after found it
        // nowhere, nor anything else of the leg (runbook 4.15). When Outlook was started during the collection, the census
        // is taken again a minute and three minutes after the sweep, and once more in a new Outlook, and the tested sweep
        // runs again on anything it finds - so the run says whether a sweep right after a crash saw everything, and still
        // leaves nothing. Each time the hub's whole store is counted too, every folder from its root, for a tagged item
        // where no sweep looks, and the run's items and the loop's drafts are looked up by their EntryIDs: after the
        // sweep, one the store still has is one no table showed it.
        if ((_starts?.Starts ?? 0) > 0)
        {
            Unlisted("right after the sweep", 0);
            foreach ((int seconds, string label) in new[] { (60, "a minute after the sweep"), (120, "three minutes after the sweep") })
            {
                Thread.Sleep(TimeSpan.FromSeconds(seconds));
                LookAgain(label);
            }

            // Whether a new Outlook - a clean close of the store and a fresh open - brings an unlisted item into its
            // folder's table, where the sweep can see it.
            if (RestartOutlook())
            {
                LookAgain("after Outlook restarted");
            }
        }
    }

    /// <summary>One look after the sweep: the census, the whole store, the lookups by EntryID, and the sweep again on anything the census finds.</summary>
    private void LookAgain(string label)
    {
        int found = Census(label);
        WholeStore(label);
        Unlisted(label, found);
        if (found > 0)
        {
            Console.WriteLine("q149: THE SWEEP MISSED " + found + " tagged item(s) the store holds " + label + " - sweeping again");
            Sweep();
        }
    }

    /// <summary>
    /// The run's items and the loop's drafts looked up by their EntryIDs, against the <paramref name="listed"/> tagged items
    /// the census found in the sweep's folders: past the sweep, an item the store still has and no table lists is one no
    /// sweep can see, and a line in capitals says how many.
    /// </summary>
    private void Unlisted(string label, int listed)
    {
        int found = Whereabouts(label) + LoopDraftWhereabouts(label);
        if (found > listed)
        {
            Console.WriteLine("q149: " + found + " ITEM(S) OF THIS RUN OPEN BY THEIR ENTRYID " + label + ", WHERE THE CENSUS LISTS " + listed
                + " TAGGED - no sweep sees an item no folder's table lists");
        }
    }

    /// <summary>
    /// Ends Outlook and starts it again with its window through the tested helper (<see cref="LiveOutlookRestart.Restart"/>,
    /// AGENTS.md's rule 7: the S7 counts first, nothing killed), once the product's session is let go. Says whether a new
    /// Outlook runs; a stop that stood aside or failed is a line, and the teardown goes on without the last look.
    /// </summary>
    private bool RestartOutlook()
    {
        ReleaseService();
        try
        {
            OutlookRestart? restart = LiveOutlookRestart.Restart(
                Settings, "the compose collection's teardown, which looks at the hub again in a new Outlook after a crash", Console.WriteLine);
            if (restart == null)
            {
                Console.WriteLine("q149: Outlook not restarted for the last look - the stop stood aside");
                return false;
            }

            return true;
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            Console.WriteLine("q149: Outlook not restarted for the last look (" + ex.GetType().Name + ": " + ex.Message + ")");
            return false;
        }
    }

    /// <summary>One census of the hub's sweep folders, written a line a folder; says how many tagged items it found in all.</summary>
    private int Census(string label)
    {
        try
        {
            int tagged = 0;
            foreach ((string text, int found) in LiveOutlookTestMailer.CensusTaggedArtifacts(Run.Hub, LiveArtifactSweep.TagText))
            {
                Console.WriteLine("q149: census " + label + ", " + text);
                tagged += found;
            }

            return tagged;
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            Console.WriteLine("q149: census " + label + " not read (" + ex.GetType().Name + ": " + (ex.InnerException?.GetType().Name ?? "no inner exception") + ")");
            return 0;
        }
    }

    /// <summary>
    /// Where each item this run recorded is now (<see cref="LiveOutlookTestMailer.WhereIsItem"/>), a line each; says how
    /// many the store still has.
    /// </summary>
    private int Whereabouts(string label)
    {
        int k = 0;
        int found = 0;
        foreach (string entryId in Run.Created)
        {
            k++;
            string where;
            try
            {
                where = LiveOutlookTestMailer.WhereIsItem(Run.Hub, entryId, Run.Marker);
                found += IsFound(where) ? 1 : 0;
            }
            catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
            {
                where = "not read (" + ex.GetType().Name + ": " + (ex.InnerException?.GetType().Name ?? "no inner exception") + ")";
            }

            Console.WriteLine("q149: " + label + ", item " + k + " of the " + Run.Created.Count + " this run recorded: " + where);
        }

        return found;
    }

    /// <summary>
    /// Where the drafts the hunt's loop made are now, looked up by their EntryIDs in one session
    /// (<see cref="LiveOutlookTestMailer.WhereAreItems"/>, <see cref="Q149Run.LoopDrafts"/>): one line, each place with how
    /// many are there and which, by the order made (<see cref="DescribeWhereabouts"/>). Says how many the store still has.
    /// </summary>
    private int LoopDraftWhereabouts(string label)
    {
        IReadOnlyList<string> made = Run.LoopDrafts;
        if (made.Count == 0)
        {
            return 0;
        }

        IReadOnlyList<string> looked = made.Count > MostLoopDraftsLookedUp ? made.Skip(made.Count - MostLoopDraftsLookedUp).ToList() : made;
        string which = looked.Count == made.Count
            ? "the " + made.Count + " draft(s) the loop made"
            : "the last " + looked.Count + " of the " + made.Count + " draft(s) the loop made, counted from the first of those";
        try
        {
            IReadOnlyList<string> where = LiveOutlookTestMailer.WhereAreItems(Run.Hub, looked, Run.Marker);
            Console.WriteLine("q149: " + label + ", " + which + ", by EntryID: " + DescribeWhereabouts(where));
            return where.Count(IsFound);
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            Console.WriteLine("q149: " + label + ", " + which + " not looked up (" + ex.GetType().Name + ": " + (ex.InnerException?.GetType().Name ?? "no inner exception") + ")");
            return 0;
        }
    }

    /// <summary>The most of the loop's drafts one look takes up by EntryID - the last ones made; a leg that crashed made at most 271 so far.</summary>
    internal const int MostLoopDraftsLookedUp = 2000;

    /// <summary>The most ranges <see cref="DescribeWhereabouts"/> writes for one place; the rest are counted.</summary>
    internal const int MostRanges = 12;

    /// <summary>Whether a place <see cref="LiveOutlookTestMailer.WhereAreItems"/> gave says the store has the item.</summary>
    internal static bool IsFound(string where)
    {
        ArgumentNullException.ThrowIfNull(where);
        return where.StartsWith("in ", StringComparison.Ordinal) || where.StartsWith("found", StringComparison.Ordinal);
    }

    /// <summary>
    /// The places <see cref="LiveOutlookTestMailer.WhereAreItems"/> gave, in the order the items were made, as one phrase:
    /// each place once, in the order it first appears, with how many items are there and which, by their places in that
    /// order - "15 in folder 3, carrying this run's marker (made 1-15); 7 not found (0x8004010F) (made 16-22)". Counts and
    /// places only, no EntryID.
    /// </summary>
    internal static string DescribeWhereabouts(IReadOnlyList<string> where)
    {
        ArgumentNullException.ThrowIfNull(where);
        if (where.Count == 0)
        {
            return "none";
        }

        List<(string Place, List<int> Positions)> places = new();
        for (int n = 0; n < where.Count; n++)
        {
            int k = places.FindIndex(p => string.Equals(p.Place, where[n], StringComparison.Ordinal));
            if (k < 0)
            {
                places.Add((where[n], new List<int>()));
                k = places.Count - 1;
            }

            places[k].Positions.Add(n + 1);
        }

        return string.Join("; ", places.Select(p => p.Positions.Count.ToString(CultureInfo.InvariantCulture) + " " + p.Place + " (made " + Ranges(p.Positions) + ")"));
    }

    /// <summary>Ascending positions as ranges, "1-15, 17, 19-22"; past <see cref="MostRanges"/> ranges the rest are counted.</summary>
    internal static string Ranges(IReadOnlyList<int> positions)
    {
        ArgumentNullException.ThrowIfNull(positions);
        List<string> ranges = new();
        int more = 0;
        int i = 0;
        while (i < positions.Count)
        {
            int j = i;
            while (j + 1 < positions.Count && positions[j + 1] == positions[j] + 1)
            {
                j++;
            }

            if (ranges.Count < MostRanges)
            {
                ranges.Add(i == j
                    ? positions[i].ToString(CultureInfo.InvariantCulture)
                    : positions[i].ToString(CultureInfo.InvariantCulture) + "-" + positions[j].ToString(CultureInfo.InvariantCulture));
            }
            else
            {
                more++;
            }

            i = j + 1;
        }

        return string.Join(", ", ranges) + (more > 0 ? ", and " + more.ToString(CultureInfo.InvariantCulture) + " more range(s)" : string.Empty);
    }

    /// <summary>
    /// The census of the hub's whole store (<see cref="LiveOutlookTestMailer.CensusTaggedArtifactsInWholeStore"/>), a line a
    /// folder that holds a tagged item and one for the store; says how many tagged items lie outside the sweep's folders,
    /// where no sweep looks. It reads, never deletes.
    /// </summary>
    private int WholeStore(string label)
    {
        try
        {
            (IReadOnlyList<string> lines, _, int outside) = LiveOutlookTestMailer.CensusTaggedArtifactsInWholeStore(Run.Hub, LiveArtifactSweep.TagText);
            foreach (string line in lines)
            {
                Console.WriteLine("q149: whole-store census " + label + ", " + line);
            }

            if (outside > 0)
            {
                Console.WriteLine("q149: " + outside + " TAGGED ITEM(S) OUTSIDE THE SWEEP'S FOLDERS " + label + " - no sweep looks there");
            }

            return outside;
        }
        catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
        {
            Console.WriteLine("q149: whole-store census " + label + " not read (" + ex.GetType().Name + ": " + (ex.InnerException?.GetType().Name ?? "no inner exception") + ")");
            return 0;
        }
    }

    private void Sweep()
    {
        ArtifactSweepPolicy.Run(
            Settings,
            store => LiveOutlookTestMailer.CountTaggedArtifacts(store, LiveArtifactSweep.TagText),
            store => LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(store, LiveArtifactSweep.TagText),
            Console.WriteLine);
    }
}

[CollectionDefinition(LiveCollections.ComposeSurface)]
public sealed class LiveQ149Collection : ICollectionFixture<LiveQ149Fixture>
{
}
