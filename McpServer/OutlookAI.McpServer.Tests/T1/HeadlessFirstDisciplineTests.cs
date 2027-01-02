// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using ModelContextProtocol.Server;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook opens no window for any tool but the three that show something, and the draft tools, whose <c>display</c>
/// parameter can turn it off. Every tool stands in exactly one of the sets below, so a new one fails here until somebody
/// decides which it is. That no window opens is proven live, by <c>T2/LiveHeadlessGuaranteeTests</c>.
/// </summary>
public sealed class HeadlessFirstDisciplineTests
{
    /// <summary>The only tools that always show an Outlook window.</summary>
    private static readonly IReadOnlyList<string> ShowMeTools =
        ["open_in_outlook", "show_search_results", "goto_folder"];

    /// <summary>Tools that open a window unless their `display` parameter says no.</summary>
    private static readonly IReadOnlyList<string> DraftDisplayTools =
        ["new_draft", "reply_draft", "replyall_draft", "forward_draft", "update_draft"];

    /// <summary>Tools that never open an Outlook window, whatever their arguments.</summary>
    private static readonly IReadOnlyList<string> HeadlessSafeTools =
        ["search", "thread", "read", "save_attachment", "outlook_health", "list_accounts", "list_folders", "find_folder",
         "create_folder",
         "list_signatures", "manage_signature", "send", "move_mail", "archive_mail", "discard_draft",
         // It reads a file and never reaches Outlook.
         "audit_log",
         // It waits for an earlier call and opens nothing itself.
         "wait_for_result",
         "list_contacts", "read_contacts", "change_contacts", "undo_contact_changes",
         // The prompt of restart_windows_search is Windows' own, not an Outlook window.
         "fix_search"];

    private static Dictionary<string, MethodInfo> DiscoverAdvertisedTools()
    {
        Dictionary<string, MethodInfo> tools = new(StringComparer.Ordinal);
        foreach (Type type in typeof(OutlookTools).Assembly.GetTypes())
        {
            if (type.GetCustomAttribute<McpServerToolTypeAttribute>() == null)
            {
                continue;
            }

            foreach (MethodInfo method in type.GetMethods(BindingFlags.Public | BindingFlags.Static))
            {
                McpServerToolAttribute? attribute = method.GetCustomAttribute<McpServerToolAttribute>();
                if (attribute?.Name is string name)
                {
                    tools[name] = method;
                }
            }
        }

        return tools;
    }

    [Fact]
    public void EveryAdvertisedTool_IsClassifiedForD33()
    {
        Dictionary<string, MethodInfo> advertised = DiscoverAdvertisedTools();
        HashSet<string> classified = new(StringComparer.Ordinal);
        foreach (string name in ShowMeTools.Concat(DraftDisplayTools).Concat(HeadlessSafeTools))
        {
            Assert.True(classified.Add(name), $"tool '{name}' is classified twice");
        }

        HashSet<string> unclassified = new(advertised.Keys, StringComparer.Ordinal);
        unclassified.ExceptWith(classified);
        Assert.True(unclassified.Count == 0,
            "New tool(s) not classified for the D33 headless-first guarantee: "
            + string.Join(", ", unclassified)
            + ". Decide whether each may create Outlook windows and add it to the matching pinned set.");

        HashSet<string> missing = new(classified, StringComparer.Ordinal);
        missing.ExceptWith(advertised.Keys);
        Assert.True(missing.Count == 0,
            "Pinned tool(s) no longer advertised: " + string.Join(", ", missing));
    }

    [Fact]
    public void OnlyDraftTools_HaveADisplayParameter_DefaultingTrue()
    {
        Dictionary<string, MethodInfo> advertised = DiscoverAdvertisedTools();
        foreach ((string name, MethodInfo method) in advertised)
        {
            ParameterInfo? display = method.GetParameters()
                .FirstOrDefault(p => string.Equals(p.Name, "display", StringComparison.OrdinalIgnoreCase));

            if (DraftDisplayTools.Contains(name))
            {
                Assert.True(display != null, $"draft tool '{name}' must expose the display parameter (D4)");
                Assert.True(display!.HasDefaultValue && Equals(display.DefaultValue, true),
                    $"draft tool '{name}' display parameter must default to true (D4)");
            }
            else
            {
                Assert.True(display == null,
                    $"tool '{name}' exposes a display parameter but is not a draft tool - "
                    + "window creation outside the show-me set violates D33");
            }
        }
    }

    [Fact]
    public void ShowMeTools_AreExactlyTheDocumentedThree()
    {
        // These three are part of what the tools promise. Adding one is a decision to take first.
        Assert.Equal(["goto_folder", "open_in_outlook", "show_search_results"],
            ShowMeTools.OrderBy(n => n, StringComparer.Ordinal).ToArray());
    }
}
