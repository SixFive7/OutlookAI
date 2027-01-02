// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// What an AI app gets to read of the search tool: its arguments, and every rule of a search that an AI has to know before it
/// calls. Only the list of tools is read, so no Outlook and no index are needed.
/// </summary>
public sealed class SearchSchemaCiTests
{
    [Fact]
    public async Task SearchInputSchema_HasNoModeParameter_AndNoFullScan()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        JsonElement? searchTool = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "search")
            {
                searchTool = tool;
                break;
            }
        }

        Assert.True(searchTool != null, "the search tool must be advertised");
        JsonElement properties = searchTool!.Value.GetProperty("inputSchema").GetProperty("properties");

        Assert.False(properties.TryGetProperty("mode", out _),
            "the search schema must not expose a 'mode' parameter");
        foreach (string retired in new[] { "exhaustive", "resume_token" })
        {
            Assert.False(properties.TryGetProperty(retired, out _), "the search schema must not expose '" + retired + "'");
        }

        Assert.DoesNotContain("exhaustive", searchTool.Value.GetRawText(), StringComparison.OrdinalIgnoreCase);

        // Every search looks for new mail, so there is nothing to choose.
        string description = searchTool.Value.GetProperty("description").GetString()!;
        Assert.Contains("Mail that came in just now is read from Outlook", description, StringComparison.Ordinal);
        Assert.Contains("advice", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("mode=", description, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The description says where query looks when nothing is chosen, and search_in, which may be left out, chooses something
    /// else.
    /// </summary>
    [Fact]
    public async Task SearchSchema_ExposesSearchIn_AndDescribesWhatQueryMatches()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        JsonElement? searchTool = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "search")
            {
                searchTool = tool;
                break;
            }
        }

        Assert.True(searchTool != null, "the search tool must be advertised");
        JsonElement properties = searchTool!.Value.GetProperty("inputSchema").GetProperty("properties");

        Assert.True(properties.TryGetProperty("search_in", out JsonElement searchIn),
            "the search schema must expose the 'search_in' parameter");
        Assert.Contains("string", DescribeJsonType(searchIn.GetProperty("type")), StringComparison.Ordinal);

        Assert.False(properties.TryGetProperty("term_scope", out _),
            "the search schema must not expose 'term_scope': the argument is called 'search_in'");

        // Its description names the three values and which one is the default.
        string paramDescription = searchIn.GetProperty("description").GetString()!;
        foreach (string wireName in new[] { "everywhere", "subject", "body" })
        {
            Assert.Contains(wireName, paramDescription, StringComparison.Ordinal);
        }

        Assert.Contains("default", paramDescription, StringComparison.OrdinalIgnoreCase);

        // It may be left out, and then a search looks everywhere, as Outlook's own search box does.
        if (searchTool.Value.GetProperty("inputSchema").TryGetProperty("required", out JsonElement required))
        {
            foreach (JsonElement name in required.EnumerateArray())
            {
                Assert.NotEqual("search_in", name.GetString());
            }
        }

        // Where query looks, and not "all mail": a search looks in certain parts of a mail.
        string description = searchTool.Value.GetProperty("description").GetString()!;
        Assert.Contains("subject", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("body", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("search_in", description, StringComparison.Ordinal);
        Assert.DoesNotContain("term_scope", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Search all locally indexed Outlook mail", description, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The description says what a search really does: whoever changes the one has to change the other. What belongs to one
    /// argument is at that argument, because Claude Code cuts the description of a tool at 2048 UTF-16 code units, without a word,
    /// and cuts no description of an argument (read from what Claude Code 2.1.234 sends).
    /// </summary>
    [Fact]
    public async Task SearchDescription_StatesEveryBehaviorChangingNuance()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        JsonElement? searchTool = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "search")
            {
                searchTool = tool;
                break;
            }
        }

        Assert.True(searchTool != null, "the search tool must be advertised");
        string description = searchTool!.Value.GetProperty("description").GetString()!;
        JsonElement parameters = searchTool.Value.GetProperty("inputSchema").GetProperty("properties");

        // How words match, as in Outlook's own search box. An AI needs it before the call, so it is in the tool's own
        // description.
        Assert.Contains("Outlook's own search box", description, StringComparison.Ordinal);
        Assert.Contains("any of its parts", description, StringComparison.Ordinal);
        Assert.Contains("beginning of a word", description, StringComparison.Ordinal);
        Assert.Contains("report.pdf", description, StringComparison.Ordinal);
        Assert.Contains("phrase of whole words", description, StringComparison.Ordinal);
        Assert.Contains("no operators", description, StringComparison.Ordinal);
        Assert.Contains("\"2024\" does not find 20245", description, StringComparison.Ordinal);
        Assert.Contains("show_search_results", description, StringComparison.Ordinal);
        foreach (string part in new[] { "subject", "body", "sender", "recipients", "attachment names", "categories" })
        {
            Assert.Contains(part, description, StringComparison.Ordinal);
        }

        Assert.Contains("from / to", description, StringComparison.Ordinal);
        Assert.Contains("a domain", parameters.GetProperty("from").GetProperty("description").GetString()!, StringComparison.Ordinal);
        Assert.Contains("a domain", parameters.GetProperty("to").GetProperty("description").GetString()!, StringComparison.Ordinal);
        Assert.Contains("two places of top", parameters.GetProperty("include_attachment_hits").GetProperty("description").GetString()!, StringComparison.Ordinal);

        // What a search does not do, so that no text says it does: the words need not be in one part of a mail, sender and
        // recipients are searched too, and no character is refused.
        Assert.DoesNotContain("same part", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("NOT matched by query", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Allowed characters", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("kind=document", description, StringComparison.OrdinalIgnoreCase);

        // What an answer rests on, why a call can take minutes, what to do with a refusal and with a call
        // held back once, and what the user has to hear:
        // that something is not on this PC or was left out.
        string[] rules =
        {
            "answers only when Windows Search holds every mail of the folders searched",
            "an empty one too",
            "Mail that came in just now is read from Outlook",
            "It waits for what comes soon, which can take minutes",
            "Otherwise it is refused and says why: relay that",
            "held back once is answered when you send it again with the code it gives",
            "except what is not on this PC",
            "notOnThisPc or advice names that, and you pass it on",
            "only after the user's yes",
            "notSearched names mailboxes the user left out: say so with the result",
            "'Not searchable'",
        };
        foreach (string rule in rules)
        {
            // Inside what the client keeps. IndexOf and the limit both count UTF-16 code units.
            int at = description.IndexOf(rule, StringComparison.Ordinal);
            Assert.True(at >= 0, "the description no longer says: " + rule);
            Assert.True(
                at + rule.Length <= DescriptionBudgetCiTests.ClientTruncationBudget,
                "a client that cuts at " + DescriptionBudgetCiTests.ClientTruncationBudget.ToString(CultureInfo.InvariantCulture)
                + " drops this rule, which ends at " + (at + rule.Length).ToString(CultureInfo.InvariantCulture) + ": " + rule);
        }

        // No answer calls itself incomplete, so nothing may tell an AI to look whether it does.
        foreach (string old in new[] { "degraded", "freshness", "index-only", "coverageGaps", "Inbox or Sent Items" })
        {
            Assert.DoesNotContain(old, searchTool.Value.GetRawText(), StringComparison.OrdinalIgnoreCase);
        }

        // The text inside an attachment is only in the index, so that of new mail cannot be searched yet. It is said at the
        // argument that chooses it.
        string attachmentFlagDescription =
            parameters.GetProperty("include_attachment_hits").GetProperty("description").GetString()!;
        Assert.Contains("came in just now is not searched yet", attachmentFlagDescription, StringComparison.Ordinal);

        // Attachments of every kind, and each hit in one is a row of its own.
        Assert.Contains("EVERY attachment type", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("images, embedded messages, calendar invites", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("isAttachmentHit=true", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("drops only those hits", attachmentFlagDescription, StringComparison.Ordinal);

        // The id of a hit is what the other tools take, and advice is there to be passed on.
        foreach (string followUpTool in new[] { "read", "thread", "save_attachment", "open_in_outlook", "move_mail", "archive_mail" })
        {
            Assert.Contains(followUpTool, description, StringComparison.Ordinal);
        }

        Assert.Contains("advice", description, StringComparison.OrdinalIgnoreCase);

        // truncated is exact, because the search looks for one hit more than it was asked for. It is said at the argument that
        // cuts the list.
        string topDescription = parameters.GetProperty("top").GetProperty("description").GetString()!;
        Assert.Contains("truncated=true", topDescription, StringComparison.Ordinal);
        Assert.Contains("1-100", topDescription, StringComparison.Ordinal);

        // A folder brings its subfolders unless the caller says otherwise. Only the folders searched have to be in the index,
        // and one mailbox that cannot be searched refuses a search over all of them.
        string folderDescription = parameters.GetProperty("folder_id").GetProperty("description").GetString()!;
        Assert.Contains("include_subfolders=false", folderDescription, StringComparison.Ordinal);
        Assert.Contains("Only the folders searched have to be complete in the index", folderDescription, StringComparison.Ordinal);
        string storeDescription = parameters.GetProperty("store_id").GetProperty("description").GetString()!;
        Assert.Contains("never silently widened", storeDescription, StringComparison.Ordinal);
        Assert.Contains("one in another mailbox still answers", storeDescription, StringComparison.Ordinal);
        Assert.Contains("the user left out is refused by name", storeDescription, StringComparison.Ordinal);
    }

    /// <summary>
    /// A folder brings its subfolders, unless include_subfolders is false, and that argument may be left out.
    /// </summary>
    [Fact]
    public async Task SearchFolderParameter_StatesOneSubfolderRule()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        JsonElement? searchTool = null;
        foreach (JsonElement tool in list.GetProperty("result").GetProperty("tools").EnumerateArray())
        {
            if (tool.GetProperty("name").GetString() == "search")
            {
                searchTool = tool;
                break;
            }
        }

        Assert.True(searchTool != null, "the search tool must be advertised");

        JsonElement schema = searchTool!.Value.GetProperty("inputSchema");
        JsonElement properties = schema.GetProperty("properties");

        string folderDescription = properties.GetProperty("folder_id").GetProperty("description").GetString()!;
        Assert.Contains("subfolders", folderDescription, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("include_subfolders=false", folderDescription, StringComparison.Ordinal);

        Assert.True(
            properties.TryGetProperty("include_subfolders", out JsonElement includeSubfolders),
            "include_subfolders must be advertised on the search tool");
        Assert.Contains("boolean", DescribeJsonType(includeSubfolders.GetProperty("type")), StringComparison.Ordinal);

        string flagDescription = includeSubfolders.GetProperty("description").GetString()!;
        Assert.Contains("Default true", flagDescription, StringComparison.Ordinal);
        Assert.Contains("that one folder only", flagDescription, StringComparison.Ordinal);

        if (schema.TryGetProperty("required", out JsonElement required))
        {
            foreach (JsonElement entry in required.EnumerateArray())
            {
                Assert.NotEqual("include_subfolders", entry.GetString());
            }
        }
    }

    /// <summary>
    /// An answer counts as complete, so what it still does not cover is said before the call, inside what a client keeps of the
    /// description: words that Windows Search did not read, and Outlook's own logs.
    /// </summary>
    [Fact]
    public async Task SearchDescription_SaysWhatACompleteAnswerDoesNotCover()
    {
        await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync();

        JsonElement list = await client.RoundTripAsync("tools/list", new { });
        string description = list.GetProperty("result").GetProperty("tools").EnumerateArray()
            .Single(t => t.GetProperty("name").GetString() == "search")
            .GetProperty("description").GetString()!;

        foreach (string rule in new[] { "A word that Windows Search did not read, as in some attachments, is not found", "'Sync Issues' "
            + "is searched only when folder_id names it" })
        {
            int at = description.IndexOf(rule, StringComparison.Ordinal);
            Assert.True(at >= 0, "the description no longer says: " + rule);
            Assert.True(at + rule.Length <= DescriptionBudgetCiTests.ClientTruncationBudget, "a client's cut drops this rule: " + rule);
        }
    }

    private static string DescribeJsonType(JsonElement type)
    {
        if (type.ValueKind == JsonValueKind.Array)
        {
            return string.Join(",", type.EnumerateArray().Select(t => t.GetString()));
        }

        return type.GetString() ?? string.Empty;
    }
}
