// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// Folders and stores addressed by ID: find_folder and create_folder, and what the tools for mail and folders say about
/// an ID in a folder_id or store_id argument. The tools for contacts and for the repairs name their own sources.
/// </summary>
public static partial class OutlookTools
{
    /// <summary>
    /// What their folder_id (and parent_id) arguments say about IDs, written once, so that the arguments do not drift
    /// apart. An agent reads here what an ID is, where it comes from, and that a name or a path is refused.
    /// </summary>
    internal const string FolderIdRule = "A folderId, copied exactly, from find_folder, list_folders, a read or a "
        + "move; a name or a path is refused.";

    /// <summary>What their store_id arguments say about IDs.</summary>
    internal const string StoreIdRule = "A storeId, from list_accounts; a name or an address is refused.";

    [McpServerTool(Name = "find_folder", ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Find folders by NAME and get their folderId, which every folder argument takes: call this when the user "
        + "names a folder ('my Projects folder', 'Archive/2026'). Read-only.\n\n"
        + "It returns up to 50 CANDIDATES, each with its folderId, store, path and item counts: exact names first, then folders "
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
}
