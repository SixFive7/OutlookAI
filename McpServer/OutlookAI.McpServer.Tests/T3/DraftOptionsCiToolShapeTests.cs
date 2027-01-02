// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of the draft tools for an importance that does not exist and a subject that is too long, as an AI app gets them.
/// They come before Outlook is asked.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class DraftOptionsCiToolShapeTests
{
    private readonly SharedServer _server;
    private readonly Xunit.Abstractions.ITestOutputHelper _output;

    public DraftOptionsCiToolShapeTests(SharedServer server, Xunit.Abstractions.ITestOutputHelper output)
    {
        _server = server;
        _output = output;
    }

    [Theory]
    [MemberData(nameof(DraftCalls.ToolsThatMakeADraft), MemberType = typeof(DraftCalls))]
    public async Task DraftTools_RejectUnknownImportance_AsAStructuredError_BeforeAnyComWork(string toolName)
    {
        JsonElement result = await _server.Client.CallToolAsync(
            toolName, DraftCalls.Arguments(toolName, ("body", "b"), ("importance", "urgent")));

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("importance", error.GetProperty("message").GetString()!, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task DraftTools_RefuseAnOverlongSubject_WithAnErrorTheModelCanSelfCorrectFrom(string toolName)
    {
        // The refusal carries all that a second try needs, and comes as the answer of a tool, which the model gets to read.
        int supplied = MailService.SubjectCharsCap + 57;
        (JsonElement payload, bool isError) = await _server.Client.CallToolWithIsErrorAsync(
            toolName, DraftCalls.Arguments(toolName, ("body", "b"), ("subject", new string('x', supplied))));
        _output.WriteLine($"{toolName} isError={isError} payload={payload.GetRawText()}");

        Assert.True(isError, $"{toolName} must flag an over-long subject as a tool error");
        JsonElement error = payload.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());

        string message = error.GetProperty("message").GetString()!;
        DraftRefusals.AssertOverlongSubjectMessage(message, supplied);

        // Refused before Outlook is asked: the build VM has none, and the answer would name it.
        Assert.DoesNotContain("Outlook", message, StringComparison.OrdinalIgnoreCase);
    }
}
