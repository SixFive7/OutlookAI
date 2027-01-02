// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The send tool over the wire, both ways, with a mail that the hub sends to itself. With a preview: the first call sends nothing
/// and shows the mail with a code, another code is refused, and the code sends. With the user's own words: one call sends. Either
/// way the same call again sends nothing, the mail arrives with the hub as its sender, and the audit log has a line for each
/// step. Every mail has the tag and this run's marker, and all are gone afterwards.
/// </summary>
[Collection(LiveCollections.Phase5)]
[Trait("Category", "Live")]
public sealed class Phase5LiveMcpToolShapeTests
{
    /// <summary>How long the copy in Sent Items may take to appear.</summary>
    private const int ArrivalSeconds = 180;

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

            // The first drafting call of every server is refused with the user's writing rules; this takes that one.
            await client.PrimeWritingRulesGateAsync();

            // The draft to send, not shown on the screen.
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

            // --- Without a code nothing is sent, and the answer shows the mail and its code.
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

            // --- A code of another draft is refused.
            JsonElement bogus = await client.CallToolAsync("send", new
            {
                id = draftEntryId,
                confirm_token = "confirm-ffffffffffffffffffffffffffffffff",
            });
            JsonElement bogusError = bogus.GetProperty("error");
            Assert.Equal("SendRefused", bogusError.GetProperty("type").GetString());
            Assert.Equal("wrong_confirm_token", bogusError.GetProperty("reason").GetString());
            Assert.Contains("Nothing was sent", bogusError.GetProperty("advice").GetString(), StringComparison.Ordinal);

            // --- The code sends. The server read back that the account is the right one.
            Stopwatch sendWatch = Stopwatch.StartNew();
            JsonElement step2 = await client.CallToolAsync("send", new { id = draftEntryId, confirm_token = token });
            sendWatch.Stop();
            // The time of day and not a stopwatch: the wait for the mail compares it with the time that Outlook gives the mail
            // that arrives. The seconds printed from it are only for somebody who reads the output.
            DateTime sentUtc = DateTime.UtcNow;
            Assert.Equal("sent", step2.GetProperty("status").GetString());
            Assert.True(step2.GetProperty("sent").GetBoolean());
            Assert.True(step2.GetProperty("accountVerified").GetBoolean(), "SendUsingAccount readback must be verified");
            Assert.Equal(Hub, step2.GetProperty("account").GetString(), ignoreCase: true);
            Assert.Equal(draftEntryId, step2.GetProperty("entryId").GetString(), ignoreCase: true);
            _output.WriteLine($"step2: sent in {sendWatch.ElapsedMilliseconds} ms, account={step2.GetProperty("account").GetString()} verified=true");

            // --- The same call again, as an app makes it that never got the answer, sends nothing.
            JsonElement repeat = await client.CallToolAsync("send", new { id = draftEntryId, confirm_token = token });
            Assert.Equal("already_sent", repeat.GetProperty("status").GetString());
            Assert.Contains("Nothing was sent by this call", repeat.GetProperty("warning").GetString(), StringComparison.Ordinal);

            // --- The mail arrives, with the hub as its sender. The Inbox shows that and not Sent Items, whose copy can come
            // later and proves no delivery.
            ComMailBrief arrived = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, sendSubject, sentUtc);
            double arrivalSeconds = (DateTime.UtcNow - sentUtc).TotalSeconds;
            Assert.True(arrived.SenderAddress != null
                && string.Equals(arrived.SenderAddress, Hub, StringComparison.OrdinalIgnoreCase),
                "the RECEIVED copy must report the hub as sender (From identity)");
            _output.WriteLine($"arrival: inbox copy {arrivalSeconds:F1} s after send, sender={arrived.SenderAddress}");

            // --- And the product finds it and reads the same sender.
            string hitId = await client.IdOfArrivedMailAsync(_fixture.Settings, Marker, arrived);
            JsonElement read = await client.CallToolAsync("read", new { id = hitId, max_body_chars = 0 });
            Assert.Equal(Hub, read.GetProperty("fromAddress").GetString(), ignoreCase: true);
            _output.WriteLine("stdio: the arrived mail read back fromAddress=hub");

            // --- A mail that was sent already is refused.
            JsonElement refuseSent = await client.CallToolAsync("send", new { id = arrived.EntryId });
            Assert.Equal("SendRefused", refuseSent.GetProperty("error").GetProperty("type").GetString());

            // --- The copy in Sent Items, which can come later.
            double sentFilingSeconds = WaitForSentItemsCopy(sentUtc);
            _output.WriteLine($"sent items: copy visible {sentFilingSeconds:F1} s after send");

            // --- The audit log has a line for each step, in their order.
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
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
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

            // --- The user's words send at once, and the answer has them.
            JsonElement sent = await client.CallToolAsync("send", new { id = draftEntryId, user_direction = Words });
            DateTime sentUtc = DateTime.UtcNow; // the time of day: see the test above
            Assert.Equal("sent", sent.GetProperty("status").GetString());
            Assert.True(sent.GetProperty("accountVerified").GetBoolean(), "SendUsingAccount readback must be verified");
            Assert.Equal(Words, sent.GetProperty("userDirection").GetString());

            // --- The same call again sends nothing.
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
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>Waits for the copy in Sent Items and gives the seconds since the mail was sent.</summary>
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

    // The real log, because the server's own process writes these lines, and AuditIsolation reaches the test's process alone.
    // This class runs on a test machine only.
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
