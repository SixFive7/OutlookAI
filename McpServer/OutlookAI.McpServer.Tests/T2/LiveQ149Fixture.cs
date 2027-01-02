// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the measurements of the compose window share (<see cref="LiveCollections.ComposeSurface"/>): the settings, the
/// count tripwire's first snapshot, the marker every subject carries, the EntryIDs this run made, the person's
/// signature files and signature settings as they were (the measurements make test signatures), the product's
/// MailService for the cells that compare against it, and the gate that keeps all of it out of a run that did not
/// select it alone.
/// <para>
/// At its end it deletes what the run made by EntryID, checks that the person's signatures are the same byte for byte
/// and every signature setting is as it was, says so in one line, and leaves the rest to the count tripwire, which
/// looks through every watched store and for every item the run recorded. So a run of a few cells proves too that no
/// tagged item is left; the guest runner reads those lines.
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

        // Every start of Outlook while the measurements run is logged, whoever causes it.
        _starts = ShouldRun ? new Q180StartObserver() : null;
    }

    public LiveTestSettings Settings { get; }

    public Q149Run Run { get; }

    public bool ShouldRun { get; }

    public SignatureDirectorySnapshot SignatureSnapshot { get; }

    /// <summary>Every signature setting in the registry as it was before the tests. One that is not put back fails the run.</summary>
    public SignatureRegistrySnapshot SignatureRegistry { get; }

    /// <summary>The product's own service, made at its first use, against whatever Outlook runs then.</summary>
    public MailService Service => _service ??= MailService.CreateDefault();

    /// <summary>
    /// Binds this test's output and says whether to run. A test the gate holds back writes one NOT RUN line and
    /// returns: these measurements restart Outlook dozens of times and take an hour, which a run of the whole tier does
    /// not wait for.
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

    /// <summary>
    /// Lets go of the product's session, so that a cell without a window starts with no client of the product attached.
    /// </summary>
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
                // The person's signature files the same byte for byte, and every signature setting as it was. The
                // registry is checked even when the files are not. The line says both held.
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

        // Outlook is in whatever state the last cell left it. The helpers below attach to it, or start it.
        int startsBefore = _starts?.Starts ?? 0;

        // After a crash: where each item this run recorded is, before its delete and after it. After a crash an item
        // can open by its EntryID while no folder's table shows it, so the census comes first and says whether the
        // tables listed it. This only reads, by EntryID, and writes no subject and no EntryID.
        if (startsBefore > 0)
        {
            Census("before the delete by EntryID");
            Whereabouts("before the delete by EntryID");
        }

        int deleted = Q149Drafts.DeleteCreated(Run);
        Console.WriteLine("q149: deleted " + deleted + " of the " + Run.Created.Count + " item(s) this run recorded, by EntryID"
            + " (Outlook started " + startsBefore + " time(s) in the collection before it, " + (_starts?.Starts ?? 0) + " after)");
        if (startsBefore > 0)
        {
            Whereabouts("after the delete by EntryID");
        }

        // What the folders the clean-up looks through in the hub hold, tagged, before it: by reading every subject and
        // by the clean-up's own restriction, and when the newest was made. Only counts and times are written. After a
        // crash it says whether the folders list every tagged item the store holds. It reads and never deletes.
        Census("before the sweep");
        if (startsBefore > 0)
        {
            WholeStore("before the sweep");
        }

        // The clean-up itself is the count tripwire's, at the end of the collection
        // (LiveArtifactSweep.AtCollectionEnd): the folders of every watched store, then every item this run recorded,
        // looked up by its EntryID and removed, and both again after a restart of Outlook when an OUTLOOK.EXE ended
        // unexpectedly. The guest runner reads its lines to call it proven that nothing is left. It runs once this
        // fixture has let go of the product's session.
    }

    /// <summary>
    /// One census of the folders the clean-up looks through in the hub, a line a folder. Says how many tagged items it
    /// found in all.
    /// </summary>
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
    /// Where each item this run recorded is now (<see cref="LiveOutlookTestMailer.WhereIsItem"/>), a line each.
    /// </summary>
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
    /// The census of the hub's whole store (<see cref="LiveOutlookTestMailer.CensusTaggedArtifactsInWholeStore"/>), a
    /// line for each folder that holds a tagged item and one for the store. Says how many tagged items lie in folders
    /// the clean-up does not look in. It reads and never deletes.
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
}

[CollectionDefinition(LiveCollections.ComposeSurface)]
public sealed class LiveQ149Collection : ICollectionFixture<LiveQ149Fixture>
{
}
