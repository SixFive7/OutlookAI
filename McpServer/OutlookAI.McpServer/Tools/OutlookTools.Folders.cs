// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// Folders and stores addressed by ID (Q131-Q136, decided by the maintainer 2026-10-11): the two
/// tools that exist because of it - find_folder (Q136 (ii)) and create_folder (Q134 (i)) - the one
/// sentence every folder_id and store_id argument carries, and the refusal of the arguments this
/// release retired (Q135 (i), <see cref="RetiredArguments"/>).
/// </summary>
public static partial class OutlookTools
{
    /// <summary>
    /// What every folder_id (and parent_id) argument says about IDs - written once, so the seven
    /// arguments cannot drift apart. An agent reads it without any doc: what an ID is, where it comes
    /// from, and that a name or a path is refused.
    /// </summary>
    internal const string FolderIdRule = "A folderId, copied exactly, from find_folder, list_folders, a hit, a read or a "
        + "move; a name or a path is refused.";

    /// <summary>What every store_id argument says about IDs.</summary>
    internal const string StoreIdRule = "A storeId, from list_accounts; a name or an address is refused.";

    [McpServerTool(Name = "find_folder", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Find folders by NAME and get their folderId, which every folder argument takes: call this when the user "
        + "names a folder ('my Projects folder', 'Archive/2026'). Read-only.\n\n"
        + "It returns CANDIDATES, each with its folderId, store, path and item counts: exact names first, then folders "
        + "whose path ends with the text ('Projects/2026' finds 2026 in Projects), then names that contain it. Capitals "
        + "make no difference. When several match, pick by store and path; if that does not settle it, ASK THE USER, never "
        + "guess. No match means Outlook lists no such folder, unless storesUnopened or foldersNotRead names what it could not open: "
        + "list_folders shows the whole tree, and create_folder makes a new one. " + MailService.OnlyOnItsServer)]
    public static async Task<CallToolResult> FindFolder(
        [Description("The folder's name, a part of it, or the end of its path ('2026', 'Projects/2026'). A space at either "
            + "end counts.")]
        string name,
        [Description("Look in this store only, which is quicker. Omit to look in every store. "
            + StoreIdRule)]
        string? store_id = null,
        CancellationToken cancellationToken = default)
    {
        return await GuardAsync(cancellationToken, () => ServerRuntime.Service.FindFolder(name, store_id));
    }

    [McpServerTool(Name = "create_folder")]
    [Description("Create ONE folder called 'name' in the folder parent_id, and get its folderId. In a contacts folder it "
        + "is a contacts folder, anywhere else a mail folder. For a top-level folder, parent_id is the store's rootFolderId "
        + "(list_accounts or list_folders). The name is used EXACTLY as given: 'Q3/Q4' makes one folder of that name. For a "
        + "folder in a new folder, make the outer one first.\n\n"
        + "Refused, with nothing created: in Deleted Items, the Outbox, or a folder that holds neither mail nor contacts; "
        + "and when parent_id already has a folder of that name (capitals make no difference): the refusal gives its "
        + "folderId, use that. This server cannot rename or delete folders. Audit-logged."
        + OutcomeHint)]
    public static async Task<CallToolResult> CreateFolder(
        [Description("The folder to make it in, or a store's rootFolderId. " + FolderIdRule)] string parent_id,
        [Description("The new folder's name. At most 255 characters, no line breaks or tabs.")] string name,
        CancellationToken cancellationToken = default)
    {
        return await GuardAsync(cancellationToken, () => ServerRuntime.Service.CreateFolder(parent_id, name));
    }

    /// <summary>
    /// The refusal of a call that passed a retired argument (<see cref="RetiredArguments"/>): an ordinary
    /// InvalidArgument error, provably unchanged - it is answered before the tool runs.
    /// </summary>
    internal static CallToolResult RetiredArgumentError(string message)
    {
        return Error("InvalidArgument", message, null, outcome: MutationOutcome.Unchanged);
    }
}

/// <summary>
/// The arguments this release retired (Q135 (i): a clean break in one release, path input refused
/// with a pointer to find_folder). An MCP server binds arguments by name and ignores names it does
/// not know - so without this, a call written for the old surface would not fail: search with
/// <c>store</c> and <c>folder</c> would run UNSCOPED and answer from every mailbox, and move_mail with
/// <c>folder</c> would fail on the missing folder_id with no word about why. Every call passes through
/// <see cref="Filter"/> first; one carrying a retired name is refused, naming what replaced it - and,
/// for a folder, the find_folder call that gets its ID.
/// <para>
/// Search's full scan is retired the same way (question 260): <c>exhaustive</c> and the <c>resume_token</c>
/// that continued one are refused, so that a caller who asked for a scan of every folder never takes an
/// ordinary search for one. <c>exhaustive: false</c> asked for an ordinary search and gets one.
/// </para>
/// </summary>
internal static class RetiredArguments
{
    /// <summary>Tool name, then the retired argument names it refuses.</summary>
    internal static readonly IReadOnlyDictionary<string, IReadOnlyList<string>> ByTool =
        new Dictionary<string, IReadOnlyList<string>>(StringComparer.Ordinal)
        {
            ["search"] = new[] { "store", "folder", "exhaustive", "resume_token" },
            ["thread"] = new[] { "store" },
            ["move_mail"] = new[] { "folder", "create_folder", "store" },
            ["list_folders"] = new[] { "store" },
            ["goto_folder"] = new[] { "store", "folder" },
            ["show_search_results"] = new[] { "store", "folder" },
        };

    /// <summary>The call-tool filter (registered in <see cref="ServerHost"/>).</summary>
    internal static McpRequestHandler<CallToolRequestParams, CallToolResult> Filter(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next)
    {
        return async (context, cancellationToken) =>
        {
            string? refusal = Refusal(context.Params?.Name, context.Params?.Arguments);
            return refusal != null
                ? OutlookTools.RetiredArgumentError(refusal)
                : await next(context, cancellationToken).ConfigureAwait(false);
        };
    }

    /// <summary>
    /// The refusal for a call to <paramref name="tool"/> with <paramref name="arguments"/>, or null when it
    /// passes no retired argument. Pure, so T1 pins every message.
    /// </summary>
    internal static string? Refusal(string? tool, IDictionary<string, JsonElement>? arguments)
    {
        if (tool == null || arguments == null || !ByTool.TryGetValue(tool, out IReadOnlyList<string>? retired))
        {
            return null;
        }

        foreach (string name in retired)
        {
            if (arguments.TryGetValue(name, out JsonElement value)
                && value.ValueKind != JsonValueKind.Null
                && !(name == "exhaustive" && value.ValueKind == JsonValueKind.False))
            {
                return Describe(tool, name, value.ValueKind == JsonValueKind.String ? value.GetString() : value.ToString());
            }
        }

        return null;
    }

    private static string Describe(string tool, string argument, string? value)
    {
        if (argument == "exhaustive" || argument == "resume_token")
        {
            return tool + " no longer takes '" + argument + "' - the full scan was removed: search answers only when the "
                + "Windows Search index holds every mail of the folders searched, and is refused with the reason when it "
                + "does not. Nothing was searched. Search again without '" + argument + "'.";
        }

        string opening = tool + " no longer takes '" + argument + "' - it was removed when folders and stores became "
            + "addressed by ID; names and paths are for display only. ";
        switch (argument)
        {
            case "folder":
                return opening + OutlookIds.FindFolderPointer(value) + " Then pass it as folder_id.";
            case "store":
                return opening + "List the stores with list_accounts and pass the store's storeId as store_id"
                    + (tool == "move_mail"
                        ? " - or nothing at all: move_mail's folder_id names its store."
                        : ".");
            case "create_folder":
                return opening + "move_mail never creates folders now: make the folder with create_folder(parent_id, "
                    + "name) first, then pass its folderId to move_mail as folder_id.";
            default:
                return opening;
        }
    }
}
