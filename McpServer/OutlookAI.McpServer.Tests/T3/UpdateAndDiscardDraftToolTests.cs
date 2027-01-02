// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The refusals of update_draft, of discard_draft, and of the attachments of every tool that writes a draft, as an AI app gets
/// them. They come before Outlook is asked.
/// </summary>
[Collection(SharedServer.Collection)]
public sealed class UpdateAndDiscardDraftToolTests
{
    private readonly SharedServer _server;

    public UpdateAndDiscardDraftToolTests(SharedServer server)
    {
        _server = server;
    }

    // ------------------------------------------------------------------ attachments

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task Attachments_QuestionMarkPath_IsRejectedBeforeAnyComWork_GivingTheOrdinaryPath(string toolName)
    {
        // Attachments.Add in Outlook crashes on a \\?\ path, whatever the file is called. The file is there and can be read, so
        // only the check of its path can refuse it.
        string file = Path.Combine(Path.GetTempPath(), "outlookai-test-question-mark-" + Guid.NewGuid().ToString("N") + ".txt");
        File.WriteAllText(file, "a file the draft tools must refuse to hand Outlook through \\\\?\\");
        try
        {
            JsonElement result = await AttachAsync(toolName, @"\\?\" + file);

            JsonElement error = result.GetProperty("error");
            Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
            string message = error.GetProperty("message").GetString()!;
            Assert.Contains(@"'\\?\" + file + @"': is a \\?\ path, and Outlook crashes", message, StringComparison.Ordinal);
            Assert.Contains("give the file's ordinary path instead, '" + file + "'", message, StringComparison.Ordinal);
            Assert.Contains("no draft was changed", message, StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(file);
        }
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task Attachments_RelativePath_IsRejectedBeforeAnyComWork_NamingThePath(string toolName)
    {
        JsonElement result = await AttachAsync(toolName, "documents\\offer.pdf");

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        string message = error.GetProperty("message").GetString()!;
        Assert.Contains("documents\\offer.pdf", message, StringComparison.Ordinal);
        Assert.Contains("absolute path", message, StringComparison.Ordinal);
        Assert.Contains("no draft was changed", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task Attachments_MissingFile_IsRejected_AndEveryBadPathIsNamed(string toolName)
    {
        string missingA = Path.Combine(Path.GetTempPath(), "outlookai-test-absent-a.pdf");
        string missingB = Path.Combine(Path.GetTempPath(), "outlookai-test-absent-b.pdf");

        JsonElement result = await AttachAsync(toolName, missingA, missingB);

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        // Both are named, so that one more call can put everything right.
        Assert.Contains(missingA, message, StringComparison.Ordinal);
        Assert.Contains(missingB, message, StringComparison.Ordinal);
        Assert.Contains("no such file", message, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(DraftCalls.AllTools), MemberType = typeof(DraftCalls))]
    public async Task Attachments_Directory_IsRejectedWithADirectorySpecificReason(string toolName)
    {
        JsonElement result = await AttachAsync(toolName, Path.GetTempPath().TrimEnd(Path.DirectorySeparatorChar));

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        Assert.Contains("is a directory", message, StringComparison.Ordinal);
    }

    private Task<JsonElement> AttachAsync(string tool, params string[] paths) =>
        _server.Client.CallToolAsync(tool, DraftCalls.Arguments(tool, ("body", "b"), ("attachments", paths)));

    // ------------------------------------------------------------------ update_draft

    [Fact]
    public async Task UpdateDraft_WithNothingToChange_IsRejectedBeforeAnyComWork()
    {
        JsonElement result = await _server.Client.CallToolAsync("update_draft", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Nothing to update: supply at least one of body / body_html / ", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_EmptyToList_IsRejected_BecauseItWouldStripEveryRecipient()
    {
        JsonElement result = await _server.Client.CallToolAsync("update_draft", new { id = "h424242", to = "   " });

        string message = result.GetProperty("error").GetProperty("message").GetString()!;
        Assert.Contains("REPLACES the To list", message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_UnknownSignature_IsRejectedBeforeAnyComWork()
    {
        JsonElement result = await _server.Client.CallToolAsync(
            "update_draft", new { id = "h424242", signature = "OutlookAI-NoSuchSignature" });

        // The same refusal as of the tools that make a draft. It comes before the id is looked up.
        JsonElement error = result.GetProperty("error");
        Assert.Equal("SignatureRefused", error.GetProperty("type").GetString());
        Assert.Equal("signature_not_usable", error.GetProperty("reason").GetString());
        Assert.Equal("unchanged", error.GetProperty("outcome").GetString());
        Assert.Contains("was not found", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    [Fact]
    public async Task UpdateDraft_UnknownId_FailsAtIdResolution_ProvingEverythingElsePassedPreComValidation()
    {
        JsonElement result = await _server.Client.CallToolAsync("update_draft", new { id = "h424242", subject = "New subject" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ discard_draft

    [Fact]
    public async Task DiscardDraft_UnknownId_IsRejectedBeforeAnyComWork()
    {
        // The client lets a hit id through: a new server knows no hit, so the call ends before anything is written.
        JsonElement result = await _server.Client.CallToolAsync("discard_draft", new { id = "h424242" });

        JsonElement error = result.GetProperty("error");
        Assert.Equal("InvalidArgument", error.GetProperty("type").GetString());
        Assert.Contains("Unknown id", error.GetProperty("message").GetString()!, StringComparison.Ordinal);
    }

    // The refusal for an EntryID that the server did not make is tested in the test's own process, by T1/DraftValidationTests:
    // over the wire the server would write it into the machine's real audit log. McpStdioClient refuses to send such a call.
}
