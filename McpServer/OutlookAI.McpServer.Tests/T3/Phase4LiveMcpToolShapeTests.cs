// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The four tools that make a draft, over the wire on a mail that the hub sent to itself: the fields of their answers, and a
/// line in the audit log for each draft. Every mail is in the hub with the tag and this run's marker, none is shown on the
/// screen, and all are gone afterwards.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class Phase4LiveMcpToolShapeTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public Phase4LiveMcpToolShapeTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public async Task DraftTools_GoldenShapes_OverRealStdio_WithAuditLines()
    {
        int auditLinesBefore = CountAuditLines();
        string seedSubject = LiveOutlookTestMailer.TaggedSubject(Marker, "t3seed");
        var draftEntryIds = new List<string>();
        try
        {
            // The mail to answer, from the hub to itself.
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, "T3 seed body " + Marker, null);
            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);

            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(8));

            string hitId = await client.IdOfArrivedMailAsync(_fixture.Settings, Marker, arrived);
            _output.WriteLine($"seed found over stdio: secondsAfterSend={(DateTime.UtcNow - sentUtc).TotalSeconds:F1}");

            // The first drafting call of every server is refused with the user's writing rules. This takes that one, and it
            // never reaches Outlook.
            await client.PrimeWritingRulesGateAsync();

            // --- The four drafts.
            JsonElement reply = await client.CallToolAsync("reply_draft", new
            {
                id = hitId,
                body = "T3 reply body " + Marker,
                display = false,
            });
            draftEntryIds.Add(AssertDraftShape(reply, "reply"));

            JsonElement replyAll = await client.CallToolAsync("replyall_draft", new
            {
                id = hitId,
                body = "T3 replyall body " + Marker,
                display = false,
            });
            draftEntryIds.Add(AssertDraftShape(replyAll, "replyall"));

            JsonElement forward = await client.CallToolAsync("forward_draft", new
            {
                id = hitId,
                body = "T3 forward body " + Marker,
                to = Hub,
                display = false,
            });
            draftEntryIds.Add(AssertDraftShape(forward, "forward"));

            JsonElement fresh = await client.CallToolAsync("new_draft", new
            {
                account = Hub,
                to = Hub,
                subject = LiveOutlookTestMailer.TaggedSubject(Marker, "t3new"),
                body = "T3 new body " + Marker,
                display = false,
            });
            draftEntryIds.Add(AssertDraftShape(fresh, "new"));

            // --- The audit log has a line for each, with the draft's EntryID.
            IReadOnlyList<string> newLines = ReadAuditLinesAfter(auditLinesBefore);
            AssertAuditLine(newLines, "reply_draft", draftEntryIds[0]);
            AssertAuditLine(newLines, "replyall_draft", draftEntryIds[1]);
            AssertAuditLine(newLines, "forward_draft", draftEntryIds[2]);
            AssertAuditLine(newLines, "new_draft", draftEntryIds[3]);
            _output.WriteLine($"audit: {newLines.Count} new lines, all four draft ops present with matching entryIds");

            Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
        }
        finally
        {
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("t3 drafts: 0 marker artifacts remain in hub");
    }

    private string AssertDraftShape(JsonElement outcome, string expectedKind)
    {
        if (!outcome.TryGetProperty("kind", out _))
        {
            // The tool answered with an error. Its text says more than a missing property would, and everything in it is the
            // test's own.
            Assert.Fail($"{expectedKind}: tool returned no draft outcome: {outcome.GetRawText()}");
        }

        Assert.Equal(expectedKind, outcome.GetProperty("kind").GetString());
        string entryId = outcome.GetProperty("entryId").GetString()!;
        Assert.True(entryId.Length >= 48, "draft outcome must carry the real EntryID");
        Assert.Equal(Hub, outcome.GetProperty("store").GetString(), ignoreCase: true);
        Assert.False(string.IsNullOrEmpty(outcome.GetProperty("folder").GetString()));
        Assert.True(outcome.GetProperty("accountResolved").GetBoolean(), expectedKind + ": accountResolved must be true");
        Assert.Equal(Hub, outcome.GetProperty("account").GetString(), ignoreCase: true);
        Assert.False(outcome.GetProperty("displayed").GetBoolean(), "tests suppress display");
        Assert.True(outcome.TryGetProperty("signatureInjected", out JsonElement sig)
            && (sig.ValueKind == JsonValueKind.True || sig.ValueKind == JsonValueKind.False));
        Assert.True(outcome.GetProperty("recipients").GetArrayLength() >= 1, expectedKind + ": recipients expected");
        if (expectedKind != "new")
        {
            Assert.False(string.IsNullOrEmpty(outcome.GetProperty("sourceEntryId").GetString()));
        }

        _output.WriteLine($"{expectedKind}_draft shape ok: store=hub displayed=false "
            + $"signatureInjected={sig.GetBoolean()} recipients={outcome.GetProperty("recipients").GetArrayLength()}");
        return entryId;
    }

    // The real log, because the server's own process writes these lines, and AuditIsolation reaches the test's process alone.
    // This class runs on a test machine only.
    private static int CountAuditLines() => AuditLines.Count(AuditLog.DefaultLogPath);

    private static IReadOnlyList<string> ReadAuditLinesAfter(int skipCount) => AuditLines.After(AuditLog.DefaultLogPath, skipCount);

    private static void AssertAuditLine(IReadOnlyList<string> lines, string operation, string entryId)
    {
        Assert.Contains(lines, l =>
            l.Contains(" op=" + operation + " ", StringComparison.Ordinal)
            && l.Contains("entryId=\"" + entryId + "\"", StringComparison.OrdinalIgnoreCase)
            && l.Contains("displayed=\"false\"", StringComparison.Ordinal));
    }
}
