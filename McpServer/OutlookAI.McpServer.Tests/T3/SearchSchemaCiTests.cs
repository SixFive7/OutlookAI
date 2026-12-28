using System.Globalization;
using System.Text.Json;

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// D34 wire-schema pin (user decision 2026-07-24: "drop the fast mode. Keep everything
/// inside of 1 tool."): the search tool advertises NO mode enum - fresh (index +
/// freshness sweep) is THE behavior - and, since question 260, no full scan either.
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

        // The description must document the always-fresh contract + graceful degradation.
        string description = searchTool.Value.GetProperty("description").GetString()!;
        Assert.Contains("fresh", description, StringComparison.OrdinalIgnoreCase);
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
        // the beginning of one, in DIFFERENT parts if need be, cut at its marks; quotes for whole words; no
        // operators. This is what a caller needs BEFORE the call, so it stays on the tool description.
        Assert.Contains("Outlook's own search box", description, StringComparison.Ordinal);
        Assert.Contains("different parts", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("beginning of a word", description, StringComparison.Ordinal);
        Assert.Contains("report.pdf", description, StringComparison.Ordinal);
        Assert.Contains("phrase of whole words", description, StringComparison.Ordinal);
        Assert.Contains("no operators", description, StringComparison.Ordinal);
        foreach (string part in new[] { "subject", "body", "sender", "recipients", "attachment names", "categories" })
        {
            Assert.Contains(part, description, StringComparison.Ordinal);
        }

        Assert.Contains("from / to", description, StringComparison.Ordinal);

        // The retired claims must not come back: words no longer have to share one part, sender and recipients
        // are searched, a star says nothing any more, and no character is refused.
        Assert.DoesNotContain("same part", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("NOT matched by query", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Allowed characters", description, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("kind=document", description, StringComparison.OrdinalIgnoreCase);

        // Freshness contract (D34 + soak fix 13): the always-on sweep, its headless
        // autostart, and the sweep block that reports its coverage. The COVERAGE RULES
        // themselves are pinned on the folder argument below - they are how-to-call
        // detail, and the sweep block reports the realised coverage per call anyway.
        Assert.Contains("mail that arrived after the last index update", description, StringComparison.Ordinal);
        Assert.Contains("sweep block", description, StringComparison.Ordinal);
        Assert.Contains("headless", description, StringComparison.OrdinalIgnoreCase);

        // The retired freshness claim (sweep limited to Inbox + Sent Items) is gone.
        Assert.DoesNotContain("Inbox or Sent Items", description, StringComparison.Ordinal);

        // DEGRADED RESULTS is the one paragraph here that is a shipped BEHAVIOR the agent
        // must act on rather than documentation: degraded=true is a SUCCESSFUL result and
        // the user has to be told. It was the paragraph the client's cut landed inside, so it
        // is now pinned word for word rather than by a single keyword.
        Assert.Contains("degraded=true", description, StringComparison.Ordinal);
        Assert.Contains("freshness=\"index-only\"", description, StringComparison.Ordinal);
        Assert.Contains("This is a SUCCESSFUL result, not an error", description, StringComparison.Ordinal);
        Assert.Contains("SAY SO TO THE USER when degraded is true", description, StringComparison.Ordinal);
        Assert.Contains("outlook_health", description, StringComparison.Ordinal);

        // ...and BOTH ways to earn degraded=true, because the flag is now wider than the
        // one value the old sentence paired it with. A description that names only
        // "index-only" teaches an agent to test freshness for that string, which reads a
        // partially-covered sweep - freshness="partial", the sweep RAN - as complete.
        Assert.Contains("freshness=\"partial\"", description, StringComparison.Ordinal);
        Assert.Contains("sweep.coverageGaps", description, StringComparison.Ordinal);
        Assert.Contains("covered only part of its scope", description, StringComparison.Ordinal);

        // The retired pairing must not come back: degraded=true no longer implies the live
        // check failed to run.
        Assert.DoesNotContain("when the live check cannot run", description, StringComparison.OrdinalIgnoreCase);

        // ... and it must survive the cut, not merely exist. A client that cuts at 2048
        // UTF-16 code units must still receive the whole instruction. The comparison is in
        // the client's own unit: IndexOf returns a UTF-16 offset and the budget is counted in
        // UTF-16 code units, so the two are directly comparable with no conversion.
        int degradedEnd = description.IndexOf("outlook_health gives the full picture", StringComparison.Ordinal);
        Assert.True(degradedEnd >= 0, "the degraded-results instruction must be intact");
        Assert.True(
            degradedEnd < DescriptionBudgetCiTests.ClientTruncationBudget,
            "the degraded-results instruction must land inside the client's truncation budget "
            + $"({DescriptionBudgetCiTests.ClientTruncationBudget}); it ends at {degradedEnd}");

        // D47: the freshness tier's REACH belongs to the flag that governs attachment
        // hits. The sweep reads the mail through COM and never opens an attachment,
        // so attachment-content matching is index-only - the fact that makes an
        // attachment-only search index-only by construction.
        string attachmentFlagDescription =
            parameters.GetProperty("include_attachment_hits").GetProperty("description").GetString()!;
        Assert.Contains(
            "The sweep never opens an attachment - its text is matched by the index alone",
            attachmentFlagDescription,
            StringComparison.Ordinal);
        Assert.Contains("only once that mail is indexed", attachmentFlagDescription, StringComparison.Ordinal);

        // Soak fix 16: attachment matching covers EVERY attachment type. The old wording
        // implied documents only, which is exactly what the Kind='document' filter did -
        // 22.6% of attachment rows were unmatchable. Attachment hits are separate rows
        // flagged with isAttachmentHit=true.
        Assert.Contains("EVERY attachment type", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("images, embedded messages, calendar invites", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("isAttachmentHit=true", attachmentFlagDescription, StringComparison.Ordinal);

        // D47, the mirror image: excluding attachment hits drops ONLY those rows. The
        // sweep keeps running - it produces message rows, which is exactly what such a
        // caller asked for - so freshness coverage is not silently narrowed by the flag.
        Assert.Contains("drops only those hits", attachmentFlagDescription, StringComparison.Ordinal);
        Assert.Contains("freshness sweep's, are unaffected", attachmentFlagDescription, StringComparison.Ordinal);

        // Results contract: the id is the currency of every follow-up tool (D39 added
        // move_mail/archive_mail), and advice is for relaying.
        foreach (string followUpTool in new[] { "read", "thread", "save_attachment", "open_in_outlook", "move_mail", "archive_mail" })
        {
            Assert.Contains(followUpTool, description, StringComparison.Ordinal);
        }

        Assert.Contains("advice", description, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("scope", description, StringComparison.OrdinalIgnoreCase);

        // Truncation is DEFINITE (over-fetch by one) and belongs to the argument that
        // causes it; the runtime advice repeats it whenever it actually happens
        // ("Result list capped at N (top); more matches exist ...").
        string topDescription = parameters.GetProperty("top").GetProperty("description").GetString()!;
        Assert.Contains("truncated=true", topDescription, StringComparison.Ordinal);
        Assert.Contains("1-100", topDescription, StringComparison.Ordinal);

        // Folder-scope contract (soak fix 15) on the folder argument: ONE rule for every
        // mode - folder includes its subfolders unless include_subfolders=false - plus
        // the delegate caveats (name matching, widening, same-name collisions), the scope
        // block, and the sweep coverage that the folder bound also decides. Every one of
        // these is re-reported at runtime by MailService (FolderScopeResolver's widening /
        // collision advice, the scope block, and SweepInfo.Scope), so the schema states
        // them once, where the argument is chosen.
        string folderDescription = parameters.GetProperty("folder_id").GetProperty("description").GetString()!;
        Assert.Contains("include_subfolders=false", folderDescription, StringComparison.Ordinal);
        Assert.Contains("Delegate", folderDescription, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("WITHOUT", folderDescription, StringComparison.Ordinal);
        Assert.Contains("folder NAME", folderDescription, StringComparison.Ordinal);
        Assert.Contains("widens", folderDescription, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("same name", folderDescription, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("scope block", folderDescription, StringComparison.Ordinal);
        Assert.Contains("that folder and its subfolders", folderDescription, StringComparison.Ordinal);
        Assert.Contains("Inbox, Sent Items, Deleted Items and Junk Email", folderDescription, StringComparison.Ordinal);

        // The default four are swept NON-recursively (SweepFolder, not SweepFolderTree).
        Assert.Contains("those four folders only, not their subfolders", folderDescription, StringComparison.Ordinal);
    }

    /// <summary>
    /// Soak-fix-15 pin: the folder ARGUMENT states ONE recursion rule for every mode
    /// (subfolders included unless include_subfolders=false), and the flag itself is on
    /// the wire as an optional boolean defaulting to true.
    /// </summary>
    [Fact]
    public async Task SearchFolderParameter_StatesOneSubfolderRule_ForEveryMode()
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
        Assert.Contains("every mode", flagDescription, StringComparison.OrdinalIgnoreCase);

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

        foreach (string rule in new[] { "does not check their words", "'Sync Issues' unless folder_id names it" })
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
