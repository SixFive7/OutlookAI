// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>The tools that write a draft, and a call of each that lacks only what a test adds.</summary>
public static class DraftCalls
{
    private static readonly string[] MakingTools = ["new_draft", "reply_draft", "replyall_draft", "forward_draft"];

    /// <summary>The four that make a draft.</summary>
    public static TheoryData<string> ToolsThatMakeADraft => new(MakingTools);

    /// <summary>Those and update_draft.</summary>
    public static TheoryData<string> AllTools => new([.. MakingTools, "update_draft"]);

    /// <summary>
    /// The arguments of a call whose mail the server does not know, so that it never gets to Outlook, with <paramref name="more"/>
    /// in them or in their place.
    /// </summary>
    public static IReadOnlyDictionary<string, object?> Arguments(string tool, params (string Name, object? Value)[] more)
    {
        Dictionary<string, object?> arguments = new(StringComparer.Ordinal) { ["display"] = false };
        if (tool == "new_draft")
        {
            arguments["account"] = "nobody@example.invalid";
            arguments["to"] = "someone@example.com";
            arguments["subject"] = "s";
        }
        else
        {
            arguments["id"] = "h424242";
            if (tool == "forward_draft")
            {
                arguments["to"] = "someone@example.com";
            }
        }

        foreach ((string name, object? value) in more)
        {
            arguments[name] = value;
        }

        return arguments;
    }
}
