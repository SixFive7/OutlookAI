// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The clean-up that deletes through MAPI (<see cref="MapiMailbox"/>), on items of this test in the hub. On the
/// Exchange VM it works in the mailbox as the server holds it, which is what it is for; on a test guest in the hub's
/// mail file, so that its deletes are proven on every run and not first on a real mailbox.
/// <para>
/// One marker of this test stands for a recorded run, another for a run nobody recorded. The clean-up is given the
/// first: its items go, also out of a test folder inside a test folder, and both folders with them. The item of the
/// second stays.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveServerCopySweepTests
{
    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveServerCopySweepTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void TheSweepThroughMapi_TakesARecordedRunsItemsAndTheirTestFolders_AndLeavesTheRest()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        bool onServer = LiveArtifactSweep.SweepsByRecordedMarkers(_fixture.Settings);
        string recorded = LiveRunMarker.ForFixture("msra");
        string unrecorded = LiveRunMarker.ForFixture("msrb");
        string folder = LiveOutlookTestMailer.TestFolderNamePrefix + "-Server-" + recorded;
        try
        {
            Draft(recorded, "in Drafts");
            Draft(unrecorded, "in Drafts");
            string filed = Draft(recorded, "in a test folder");
            LiveIds.CreateTestFolder(_fixture.Service, hub, LiveIds.RootFolderId(_fixture.Service, hub), folder);
            Assert.True(LiveOutlookTestMailer.FileTaggedItemInNewTestFolder(hub, recorded, filed, new[] { folder }, folder + "-Below").FolderCreated);

            (string profile, byte[] storeId) = LiveOutlookTestMailer.ReadStoreAddress(hub);
            (int Recorded, int Unrecorded, int Folders) There()
            {
                IReadOnlyList<ServerFolder> folders = MapiMailbox.Use(profile, storeId, onServer, forWriting: false, mailbox => mailbox.Read());
                int Of(string marker) => folders.SelectMany(f => f.Items).Count(i => i.Subject?.Contains(marker, StringComparison.Ordinal) == true);
                return (Of(recorded), Of(unrecorded), folders.Count(f => f.Name.StartsWith(folder, StringComparison.Ordinal)));
            }

            // What Outlook made a moment ago takes a while to reach the server.
            Assert.Equal((2, 1, 2), Until(There, there => there == (2, 1, 2)));

            // Its output may not look like that of a run's last clean-up, which the runner counts: here one mail is meant to stay.
            string? refusal = LiveArtifactSweep.SweepThroughMapi(
                hub, onServer, recorded, Array.Empty<string>(), TimeSpan.Zero, line => _output.WriteLine("this test's own sweep: " + line));

            Assert.StartsWith(ServerCopySweep.Left, refusal, StringComparison.Ordinal); // the item of the run nobody recorded
            Assert.Equal((0, 1, 0), There());
            Assert.Equal(0, Until(() => LiveOutlookTestMailer.CountTaggedArtifacts(hub, recorded), left => left == 0));
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTestFolders(hub);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(hub, recorded);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(hub, unrecorded);
        }

        // Reads until the reading is the one waited for, for two minutes at the most, and returns the last reading.
        static T Until<T>(Func<T> read, Func<T, bool> arrived)
        {
            LiveWaitBudget wait = LiveWaitBudget.Of(TimeSpan.FromMinutes(2));
            T reading = read();
            while (!arrived(reading) && wait.HasTimeLeft)
            {
                Thread.Sleep(TimeSpan.FromSeconds(2));
                reading = read();
            }

            return reading;
        }

        string Draft(string marker, string label) => LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
            hub, LiveOutlookTestMailer.TaggedSubject(marker, "server copy sweep, " + label), "server copy sweep " + marker, Array.Empty<string>());
    }
}
