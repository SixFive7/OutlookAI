using System.Diagnostics;
using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// T3 live acceptance for the send tool over REAL stdio MCP against the built server exe, both
/// ways of Q257 (decided by the maintainer 2026-12-21). The preview and the code: a tagged hub
/// draft is created via the draft layer, the first send call sends nothing and shows the mail
/// with a confirm code, a code that is not this draft's is refused, the code sends, and the same
/// call repeated sends nothing. The user's words: one call with user_direction sends, and the
/// same call repeated sends nothing. Arrival is verified on the INBOX side (Phase-2 fact: the
/// Sent copy lags) via COM read-back AND the product surface (search fresh + read), the From
/// identity is asserted = the hub account (Phase-4 putref lesson), Sent Items filing is verified
/// lag-tolerantly, and an audit line is asserted for EVERY step. All artifacts are hub-only
/// (S2/D20), tagged + marker'd and deleted to stable zero (S3).
/// </summary>
[Collection(LiveCollections.Phase5)]
[Trait("Category", "Live")]
public sealed class Phase5LiveMcpToolShapeTests
{
    /// <summary>
    /// How long a sent mail may take to come back through the mail server, whether it is
    /// read back from the Inbox or from the Sent Items copy.
    /// </summary>
    private const int ArrivalSeconds = 180;

    /// <summary>How long a just-sent mail may take to become readable over stdio.</summary>
    private const int ReadableHitSeconds = 120;

    private readonly LivePhase5Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public Phase5LiveMcpToolShapeTests(LivePhase5Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "Transport")]
    public async Task SendTool_TwoStepFlow_RoundTrip_OverRealStdio_WithAuditLines()
    {
        int auditBefore = CountAuditLines();
        string sendSubject = _fixture.TaggedSubject("send-rt");
        try
        {
            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(10));

            // The first drafting call of a server process is answered with the user's writing
            // rules instead of the work (WritingRulesGate); spend it before the real draft.
            await client.PrimeWritingRulesGateAsync();

            // Draft via the draft layer (D4 default path), display suppressed for tests.
            JsonElement draft = await client.CallToolAsync("new_draft", new
            {
                account = Hub,
                to = Hub,
                subject = sendSubject,
                body = "Phase-5 send round-trip body " + Marker,
                display = false,
            });
            string draftEntryId = draft.GetProperty("entryId").GetString()!;
            Assert.True(draft.GetProperty("accountResolved").GetBoolean());

            // --- STEP 1: send WITHOUT a code sends nothing and shows the mail, with its code.
            Stopwatch step1Watch = Stopwatch.StartNew();
            JsonElement step1 = await client.CallToolAsync("send", new { id = draftEntryId });
            step1Watch.Stop();
            Assert.Equal("confirmation_required", step1.GetProperty("status").GetString());
            Assert.False(step1.GetProperty("sent").GetBoolean(), "step 1 must never send");
            string token = step1.GetProperty("confirmToken").GetString()!;
            Assert.StartsWith("confirm-", token, StringComparison.Ordinal);
            Assert.Contains("NOT SENT", step1.GetProperty("warning").GetString(), StringComparison.Ordinal);
            Assert.False(step1.TryGetProperty("tokenExpiresInSeconds", out _), "the code has no clock since Q257");
            Assert.Contains(Marker, step1.GetProperty("body").GetString(), StringComparison.Ordinal);
            Assert.Equal(sendSubject, step1.GetProperty("subject").GetString());
            Assert.Equal(Hub, step1.GetProperty("account").GetString(), ignoreCase: true);
            Assert.Equal(Hub, step1.GetProperty("store").GetString(), ignoreCase: true);
            Assert.Equal(draftEntryId, step1.GetProperty("entryId").GetString(), ignoreCase: true);
            Assert.True(step1.GetProperty("recipients").GetArrayLength() >= 1);
            _output.WriteLine($"step1 golden: preview with code in {step1Watch.ElapsedMilliseconds} ms");

            // --- NEGATIVE over stdio: a code that is not this draft's refuses with the SendRefused shape.
            JsonElement bogus = await client.CallToolAsync("send", new
            {
                id = draftEntryId,
                confirm_token = "confirm-ffffffffffffffffffffffffffffffff",
            });
            JsonElement bogusError = bogus.GetProperty("error");
            Assert.Equal("SendRefused", bogusError.GetProperty("type").GetString());
            Assert.Equal("wrong_confirm_token", bogusError.GetProperty("reason").GetString());
            Assert.Contains("Nothing was sent", bogusError.GetProperty("advice").GetString(), StringComparison.Ordinal);

            // --- STEP 2: the code sends; identity readback-verified server-side.
            Stopwatch sendWatch = Stopwatch.StartNew();
            JsonElement step2 = await client.CallToolAsync("send", new { id = draftEntryId, confirm_token = token });
            sendWatch.Stop();
            // Wall clock ON PURPOSE, unlike the poll budgets below. This instant becomes the
            // base of a DASL sweep window compared against the DateReceived Outlook stamps on
            // the arriving copy, so it must be real calendar time on both sides. The latency
            // figures derived from it are diagnostics printed to the test log; a clock jump
            // would misreport a number nothing asserts on, which is the right trade against
            // sweeping the wrong window.
            DateTime sentUtc = DateTime.UtcNow;
            Assert.Equal("sent", step2.GetProperty("status").GetString());
            Assert.True(step2.GetProperty("sent").GetBoolean());
            Assert.True(step2.GetProperty("accountVerified").GetBoolean(), "SendUsingAccount readback must be verified");
            Assert.Equal(Hub, step2.GetProperty("account").GetString(), ignoreCase: true);
            Assert.Equal(draftEntryId, step2.GetProperty("entryId").GetString(), ignoreCase: true);
            _output.WriteLine($"step2: sent in {sendWatch.ElapsedMilliseconds} ms, account={step2.GetProperty("account").GetString()} verified=true");

            // --- REPEAT: the same call again, as an app that never got the answer sends it, sends nothing.
            JsonElement repeat = await client.CallToolAsync("send", new { id = draftEntryId, confirm_token = token });
            Assert.Equal("already_sent", repeat.GetProperty("status").GetString());
            Assert.Contains("Nothing was sent by this call", repeat.GetProperty("warning").GetString(), StringComparison.Ordinal);

            // --- ARRIVAL: Inbox side via independent COM read-back (Phase-2 fact 4:
            // never verify a send via Sent Items). From identity = hub (Phase-4 lesson).
            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, sendSubject, sentUtc);
            double arrivalSeconds = (DateTime.UtcNow - sentUtc).TotalSeconds;
            Assert.True(arrived.SenderAddress != null
                && string.Equals(arrived.SenderAddress, Hub, StringComparison.OrdinalIgnoreCase),
                "the RECEIVED copy must report the hub as sender (From identity)");
            _output.WriteLine($"arrival: inbox copy {arrivalSeconds:F1} s after send, sender={arrived.SenderAddress}");

            // --- Product surface: the sent mail is findable via search(fresh) over
            // stdio and reads back with the hub From identity.
            (string hitId, JsonElement read) = await FindReadableHitAsync(client, sendSubject);
            Assert.Equal(Hub, read.GetProperty("fromAddress").GetString(), ignoreCase: true);
            _output.WriteLine($"stdio: hit {hitId} read back fromAddress=hub");

            // --- NEGATIVE: sending the ARRIVED (already sent) copy refuses.
            JsonElement refuseSent = await client.CallToolAsync("send", new { id = arrived.EntryId });
            Assert.Equal("SendRefused", refuseSent.GetProperty("error").GetProperty("type").GetString());

            // --- Sent Items filing (lag-tolerant per Phase-2 fact).
            double sentFilingSeconds = WaitForSentItemsCopy(sentUtc);
            _output.WriteLine($"sent items: copy visible {sentFilingSeconds:F1} s after send");

            // --- AUDIT: one line for EVERY step of the flow.
            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            int issuedIndex = IndexOfLine(lines, " op=send_token_issued ", draftEntryId, null);
            int startedIndex = IndexOfLine(lines, " op=send_started ", draftEntryId, "approvedBy=\"confirm_token\"");
            int sendIndex = IndexOfLine(lines, " op=send ", draftEntryId, "accountVerified=\"true\"");
            Assert.True(issuedIndex >= 0, "send_token_issued audit line missing");
            Assert.True(startedIndex >= 0, "send_started audit line missing (approvedBy confirm_token)");
            Assert.True(sendIndex >= 0, "send audit line missing (accountVerified)");
            Assert.True(issuedIndex < startedIndex && startedIndex < sendIndex, "preview, start and send must be audited in that order");
            Assert.True(IndexOfLine(lines, " op=send_refused ", draftEntryId, "reason=\"wrong_confirm_token\"") >= 0,
                "wrong-code refusal audit line missing");
            Assert.True(IndexOfLine(lines, " op=send_refused ", draftEntryId, "reason=\"already_sent\"") > sendIndex,
                "repeat audit line missing");
            Assert.True(IndexOfLine(lines, " op=send_refused ", arrived.EntryId, "reason=\"not_an_unsent_draft\"") >= 0,
                "already-sent refusal audit line missing");
            _output.WriteLine($"audit: {lines.Count} new lines - token_issued -> send_started -> send ordered, refusals and repeat present");

            Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
        }
        finally
        {
            // Inbox/Sent copies can materialize AFTER a one-shot cleanup pass
            // (Phase-4 live finding) - loop delete+count until stable zero.
            int deleted = 0;
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
                    break;
                }
                catch (Exception) when (attempt < 2)
                {
                    await Task.Delay(1000);
                }
            }

            _output.WriteLine($"cleanup: taggedArtifactsDeleted={deleted} (stable zero)");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        _output.WriteLine("send round-trip: 0 marker artifacts remain in hub");
    }

    [Fact]
    [Trait("Requires", "Transport")]
    public async Task SendTool_TheUsersWords_SendInOneCall_OverRealStdio_AndARepeatSendsNothing()
    {
        const string Words = "Send it yourself when it is done, don't ask me.";
        int auditBefore = CountAuditLines();
        string sendSubject = _fixture.TaggedSubject("send-words");
        try
        {
            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(10));
            await client.PrimeWritingRulesGateAsync();

            JsonElement draft = await client.CallToolAsync("new_draft", new
            {
                account = Hub,
                to = Hub,
                subject = sendSubject,
                body = "Send in one call " + Marker,
                display = false,
            });
            string draftEntryId = draft.GetProperty("entryId").GetString()!;

            // --- ONE CALL: the user's words send at once, and come back as kept.
            JsonElement sent = await client.CallToolAsync("send", new { id = draftEntryId, user_direction = Words });
            DateTime sentUtc = DateTime.UtcNow; // wall clock on purpose: see the test above
            Assert.Equal("sent", sent.GetProperty("status").GetString());
            Assert.True(sent.GetProperty("accountVerified").GetBoolean(), "SendUsingAccount readback must be verified");
            Assert.Equal(Words, sent.GetProperty("userDirection").GetString());

            // --- REPEAT: the same call, as an app that never got the answer sends it, sends nothing.
            JsonElement repeat = await client.CallToolAsync("send", new { id = draftEntryId, user_direction = Words });
            Assert.Equal("already_sent", repeat.GetProperty("status").GetString());

            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, sendSubject, sentUtc);
            Assert.True(
                string.Equals(arrived.SenderAddress, Hub, StringComparison.OrdinalIgnoreCase),
                "the RECEIVED copy must report the hub as sender (From identity)");

            IReadOnlyList<string> lines = ReadAuditLinesAfter(auditBefore);
            string words = "userDirection=\"" + Words + "\"";
            Assert.True(IndexOfLine(lines, " op=send_token_issued ", draftEntryId, null) < 0, "one call gives no code");
            int startedIndex = IndexOfLine(lines, " op=send_started ", draftEntryId, "approvedBy=\"user_direction\"");
            int sendIndex = IndexOfLine(lines, " op=send ", draftEntryId, words);
            Assert.True(startedIndex >= 0 && lines[startedIndex].Contains(words, StringComparison.Ordinal),
                "send_started must carry the user's words");
            Assert.True(sendIndex > startedIndex, "the send line must carry the words and follow its start");
            Assert.True(IndexOfLine(lines, " op=send_refused ", draftEntryId, "reason=\"already_sent\"") > sendIndex,
                "repeat audit line missing");
            _output.WriteLine($"one call: sent, repeat answered already_sent, {lines.Count} new audit lines");

            Assert.True(await client.CloseAndAwaitExitAsync(TimeSpan.FromSeconds(30)), "server must exit on stdin close");
        }
        finally
        {
            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            _output.WriteLine($"cleanup: taggedArtifactsDeleted={deleted} (stable zero)");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    // ------------------------------------------------------------------ helpers

    // The Inbox-arrival wait is LiveInboxArrival.WaitFor (2026-10-03), not a private copy: this
    // file's own loop swept the hub every three seconds and never asked Outlook to deliver, and
    // on the first guest live run the sent mail sat in the local sink for the whole deadline -
    // the send had triggered no fetch at all - while the shared wait would have nudged.

    /// <summary>
    /// Polls search(fresh) over stdio for the subject and returns the first hit that
    /// READS successfully (index rows of just-deleted drafts can linger - Phase-2
    /// fact 9 - so unlocatable hits are skipped, not failed).
    /// </summary>
    private async Task<(string HitId, JsonElement Read)> FindReadableHitAsync(McpStdioClient client, string subject)
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(ReadableHitSeconds);
        while (wait.HasTimeLeft)
        {
            JsonElement search = await client.CallToolAsync("search", new
            {
                query = Marker,
                store_id = WireIds.StoreId(Hub),
                include_attachment_hits = false,
                top = 25,
            });
            foreach (JsonElement hit in search.GetProperty("hits").EnumerateArray())
            {
                if (!hit.TryGetProperty("subject", out JsonElement subjectProp)
                    || subjectProp.GetString() != subject)
                {
                    continue;
                }

                string hitId = hit.GetProperty("id").GetString()!;
                JsonElement read = await client.CallToolAsync("read", new { id = hitId, max_body_chars = 0 });
                if (read.TryGetProperty("error", out _))
                {
                    continue; // stale index row of the deleted draft - try the next hit
                }

                return (hitId, read);
            }

            await Task.Delay(3000);
        }

        throw new TimeoutException($"Sent mail not readable over stdio within {ReadableHitSeconds} s.");
    }

    /// <summary>Sent Items filing check via direct folder count (lag-tolerant, Phase-2 fact).</summary>
    private double WaitForSentItemsCopy(DateTime sentUtc)
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(ArrivalSeconds);
        while (wait.HasTimeLeft)
        {
            if (LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker, new[] { 5 }) >= 1)
            {
                return (DateTime.UtcNow - sentUtc).TotalSeconds;
            }

            Thread.Sleep(3000);
        }

        throw new TimeoutException(
            $"Sent Items copy of the sent mail not visible within {ArrivalSeconds} s.");
    }

    // The REAL log, deliberately: the lines asserted here are written by the server CHILD process,
    // which this test process's audit redirect (AuditIsolation, Q86) cannot reach - nothing may
    // redirect a shipped process. This class runs only in the live tier, on a test machine.
    private static int CountAuditLines() => AuditLines.Count(AuditLog.DefaultLogPath);

    private static IReadOnlyList<string> ReadAuditLinesAfter(int skipCount) => AuditLines.After(AuditLog.DefaultLogPath, skipCount);

    private static int IndexOfLine(IReadOnlyList<string> lines, string opFragment, string entryId, string? extraFragment)
    {
        for (int i = 0; i < lines.Count; i++)
        {
            if (lines[i].Contains(opFragment, StringComparison.Ordinal)
                && lines[i].Contains("entryId=\"" + entryId + "\"", StringComparison.OrdinalIgnoreCase)
                && (extraFragment == null || lines[i].Contains(extraFragment, StringComparison.Ordinal)))
            {
                return i;
            }
        }

        return -1;
    }
}
