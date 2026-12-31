// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// D34 wire-schema pin (user decision 2026-07-24: "drop the fast mode. Keep everything
/// inside of 1 tool."): the search tool advertises NO mode enum - new mail is always
/// read from Outlook - and, since question 260, no full scan either.
/// CI-safe: tools/list needs no Outlook and no index.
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
            "the search schema must not expose a 'mode' parameter (removed by D34)");
        foreach (string retired in new[] { "exhaustive", "resume_token" })
        {
            Assert.False(properties.TryGetProperty(retired, out _), "the search schema must not expose '" + retired + "' (question 260)");
        }

        Assert.DoesNotContain("exhaustive", searchTool.Value.GetRawText(), StringComparison.OrdinalIgnoreCase);

        // New mail is looked for in every search, so there is nothing to choose.
        string description = searchTool.Value.GetProperty("description").GetString()!;
        Assert.Contains("Mail that came in just now is read from Outlook", description, StringComparison.Ordinal);
        Assert.Contains("advice", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("mode=", description, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// D40 wire pin (user order 2026-07-26, SF-6 fix): the search_in argument exists,
    /// is a string, and the tool description states plainly what 'query' matches by
    /// default - subject AND body - instead of the old "search all ... mail" overpromise
    /// that hid a body-content-only predicate.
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
            "the search schema must expose the 'search_in' parameter (D40, renamed 2026-07-26)");
        Assert.Contains("string", DescribeJsonType(searchIn.GetProperty("type")), StringComparison.Ordinal);

        // The pre-rename name must be gone from the wire entirely.
        Assert.False(properties.TryGetProperty("term_scope", out _),
            "the search schema must not expose the old 'term_scope' name (renamed to 'search_in')");

        // The parameter description must name all three values and explain the default.
        string paramDescription = searchIn.GetProperty("description").GetString()!;
        foreach (string wireName in new[] { "everywhere", "subject", "body" })
        {
            Assert.Contains(wireName, paramDescription, StringComparison.Ordinal);
        }

        Assert.Contains("default", paramDescription, StringComparison.OrdinalIgnoreCase);

        // search_in must be optional - omitting it looks everywhere, as Outlook's own search box does.
        if (searchTool.Value.GetProperty("inputSchema").TryGetProperty("required", out JsonElement required))
        {
            foreach (JsonElement name in required.EnumerateArray())
            {
                Assert.NotEqual("search_in", name.GetString());
            }
        }

        // The tool description must say what 'query' matches, and must not repeat the
        // pre-D40 overpromise ("Search all locally indexed Outlook mail ...").
        string description = searchTool.Value.GetProperty("description").GetString()!;
        Assert.Contains("subject", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("body", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("search_in", description, StringComparison.Ordinal);
        Assert.DoesNotContain("term_scope", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Search all locally indexed Outlook mail", description, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Description-rewrite pin (user order 2026-07-26): the description is a USAGE
    /// contract - every nuance that changes behavior must be stated. Each assertion
    /// below is a claim verified against the shipped code; changing the behavior
    /// without changing the sentence (or vice versa) must fail here.
    /// <para>
    /// Re-homed 2026-08-17 (client-truncation fix, see DescriptionBudgetCiTests): the tool
    /// description had grown to 3912 characters, and Claude Code cuts a tool description at
    /// 2048 UTF-16 code units - positionally and silently - so from "only mail f|rom roughly
    /// the last few minutes" onward NOTHING below reached the model. Every claim pinned here
    /// still has to be on the wire; several are now pinned on the ARGUMENT that owns them
    /// (the schema's own, separately budgeted surface) instead of on the tool description,
    /// and the ones that only describe the ANSWER are pinned against the runtime payload that
    /// already reports them.
    /// </para>
    /// <para>
    /// The re-homing was VALID, and that is now measured rather than hoped. 2026-08-18,
    /// client 2.1.234, read off the client's own outbound request: the cut is PER STRING and
    /// there is no per-tool bucket at all - a 17,411-byte serialized entry arrived intact -
    /// so moving detail from the description onto the arguments moved it out of a capped
    /// string into an uncapped one, rather than from one capped bucket into the same bucket.
    /// The opposite reading, which would have made this trim a no-op, is disproved.
    /// </para>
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

        // Matching contract (question 260): the words of Outlook's own search box - every word required, each
        // the beginning of one, in any part of the mail, cut at its marks; quotes for whole words; no
        // operators. This is what a caller needs BEFORE the call, so it stays on the tool description.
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

        // The retired claims must not come back: words no longer have to share one part, sender and recipients
        // are searched, a star says nothing any more, and no character is refused.
        Assert.DoesNotContain("same part", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("NOT matched by query", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Allowed characters", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("kind=document", description, StringComparison.OrdinalIgnoreCase);

        // Answer or refusal (question 260): what an answer rests on, that a call can take minutes because it waits by
        // itself, that a refusal is relayed with its reason, that one held back once is called again, that a repair needs the user's yes, and what
        // is left out or not on this PC and has to be said (275, 284).
        string[] rules =
        {
            "answers only when Windows Search holds every mail of the folders searched",
            "an empty one too",
            "Mail that came in just now is read from Outlook",
            "It waits for what comes soon, which can take minutes",
            "Otherwise it is refused and says why: relay that",
            "held back once is answered when called again",
            "except what is not on this PC",
            "notOnThisPc or advice names that, and you pass it on",
            "only after the user's yes",
            "notSearched names mailboxes the user left out: say so with the result",
            "'Not searchable'",
        };
        foreach (string rule in rules)
        {
            // Each has to survive the client's cut and not merely exist: IndexOf and the budget both count UTF-16 units.
            int at = description.IndexOf(rule, StringComparison.Ordinal);
            Assert.True(at >= 0, "the description no longer says: " + rule);
            Assert.True(
                at + rule.Length <= DescriptionBudgetCiTests.ClientTruncationBudget,
                "a client that cuts at " + DescriptionBudgetCiTests.ClientTruncationBudget.ToString(CultureInfo.InvariantCulture)
                + " drops this rule, which ends at " + (at + rule.Length).ToString(CultureInfo.InvariantCulture) + ": " + rule);
        }

        // No answer calls itself incomplete any more, so nothing may tell an agent to look whether it does.
        foreach (string old in new[] { "degraded", "freshness", "index-only", "coverageGaps", "Inbox or Sent Items" })
        {
            Assert.DoesNotContain(old, searchTool.Value.GetRawText(), StringComparison.OrdinalIgnoreCase);
        }

        // The text inside an attachment is the index's alone, so for new mail it is not searched yet: said where the
        // argument is chosen.
        string attachmentFlagDescription =
            parameters.GetProperty("include_attachment_hits").GetProperty("description").GetString()!;
        Assert.Contains("came in just now is not searched yet", attachmentFlagDescription, StringComparison.Ordinal);

        // Soak fix 16: attachment matching covers EVERY attachment type. The old wording
        // implied documents only, which is exactly what the Kind='document' filter did -
        // 22.6% of attachment rows were unmatchable. Attachment hits are separate rows
        // flagged with isAttachmentHit=true.
        Assert.Contains("EVERY attachment type", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("images, embedded messages, calendar invites", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("isAttachmentHit=true", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("drops only those hits", attachmentFlagDescription, StringComparison.Ordinal);

        // Results contract: the id is the currency of every follow-up tool (D39 added
        // move_mail/archive_mail), and advice is for relaying.
        foreach (string followUpTool in new[] { "read", "thread", "save_attachment", "open_in_outlook", "move_mail", "archive_mail" })
        {
            Assert.Contains(followUpTool, description, StringComparison.Ordinal);
        }

        Assert.Contains("advice", description, StringComparison.OrdinalIgnoreCase);

        // Truncation is DEFINITE (over-fetch by one) and belongs to the argument that
        // causes it; the runtime advice repeats it whenever it actually happens
        // ("Result list capped at N (top); more matches exist ...").
        string topDescription = parameters.GetProperty("top").GetProperty("description").GetString()!;
        Assert.Contains("truncated=true", topDescription, StringComparison.Ordinal);
        Assert.Contains("1-100", topDescription, StringComparison.Ordinal);

        // Folder scope (soak fix 15): a folder includes its subfolders unless include_subfolders=false. The way folders of a
        // shared mailbox are found is no longer the caller's concern: a search that cannot tell them apart is refused. What
        // is: only the folders searched have to be in the index, and one mailbox that cannot be searched refuses all.
        string folderDescription = parameters.GetProperty("folder_id").GetProperty("description").GetString()!;
        Assert.Contains("include_subfolders=false", folderDescription, StringComparison.Ordinal);
        Assert.Contains("Only the folders searched have to be complete in the index", folderDescription, StringComparison.Ordinal);
        string storeDescription = parameters.GetProperty("store_id").GetProperty("description").GetString()!;
        Assert.Contains("never silently widened", storeDescription, StringComparison.Ordinal);
        Assert.Contains("one in another mailbox still answers", storeDescription, StringComparison.Ordinal);
        Assert.Contains("the user left out is refused by name", storeDescription, StringComparison.Ordinal);
    }

    /// <summary>
    /// Soak-fix-15 pin: the folder ARGUMENT states one recursion rule (subfolders included
    /// unless include_subfolders=false), and the flag itself is on the wire as an optional
    /// boolean defaulting to true.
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

        // Optional argument: an existing caller that never passes it keeps working.
        if (schema.TryGetProperty("required", out JsonElement required))
        {
            foreach (JsonElement entry in required.EnumerateArray())
            {
                Assert.NotEqual("include_subfolders", entry.GetString());
            }
        }
    }

    /// <summary>
    /// Question 260: an answer that calls itself complete has to say what it does not cover, before the call: words Windows
    /// Search did not read, and Outlook's own logs. Inside what a client keeps of the description.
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
