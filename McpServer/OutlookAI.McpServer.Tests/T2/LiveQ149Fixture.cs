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

        // After a crash, where each item this run recorded is before its delete and after it (stream K2, point 6): three
        // crashes on one guest deleted the run's source by its EntryID, and the census right after found it in no
        // sweep folder. Read-only, by EntryID; no subject is written.
        if (startsBefore > 0)
        {
            Whereabouts("before the delete by EntryID");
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
        // is taken again a minute and three minutes after the sweep, and the tested sweep runs again on anything it finds -
        // so the run says whether a sweep right after a crash saw everything, and still leaves nothing. Each time the hub's
        // whole store is counted too, every folder from its root, for a tagged item where no sweep looks.
        if ((_starts?.Starts ?? 0) > 0)
        {
            foreach ((int seconds, string label) in new[] { (60, "a minute after the sweep"), (120, "three minutes after the sweep") })
            {
                Thread.Sleep(TimeSpan.FromSeconds(seconds));
                int found = Census(label);
                WholeStore(label);
                if (found > 0)
                {
                    Console.WriteLine("q149: THE SWEEP MISSED " + found + " tagged item(s) the store holds " + label + " - sweeping again");
                    Sweep();
                }
            }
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

    /// <summary>Where each item this run recorded is now (<see cref="LiveOutlookTestMailer.WhereIsItem"/>), a line each.</summary>
    private void Whereabouts(string label)
    {
        int k = 0;
        foreach (string entryId in Run.Created)
        {
            k++;
            string where;
            try
            {
                where = LiveOutlookTestMailer.WhereIsItem(Run.Hub, entryId, Run.Marker);
            }
            catch (Exception ex) when (ex is InvalidOperationException or TimeoutException)
            {
                where = "not read (" + ex.GetType().Name + ": " + (ex.InnerException?.GetType().Name ?? "no inner exception") + ")";
            }

            Console.WriteLine("q149: " + label + ", item " + k + " of the " + Run.Created.Count + " this run recorded: " + where);
        }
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
