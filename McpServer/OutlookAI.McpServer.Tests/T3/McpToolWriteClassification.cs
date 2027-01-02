// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>What one MCP tool can do to the machine the server runs on.</summary>
public enum McpToolEffect
{
    /// <summary>
    /// Not in <see cref="McpToolWriteClassification.Tools"/>. It is the value 0, so that a tool nobody classified is treated as
    /// one that writes.
    /// </summary>
    Unclassified = 0,

    /// <summary>
    /// Changes nothing outside the server's process: no mail, folder, signature, registry value or file, and nothing on the
    /// user's screen. It may start Outlook and read from it and from the Windows Search index.
    /// </summary>
    ReadOnly = 1,

    /// <summary>Can change something outside the server's process; each entry says what.</summary>
    Writes = 2,
}

/// <summary>What one tool can do, and why it is classified so.</summary>
/// <param name="Effect">Whether the tool is read-only.</param>
/// <param name="Why">One sentence to check against the tool's code.</param>
public sealed record McpToolClassification(McpToolEffect Effect, string Why);

/// <summary>
/// Every tool of the server, as one that only reads or one that can write. <see cref="McpStdioClient"/> goes by it on a read-only
/// machine.
/// <para>
/// A list of its own, because only five tools have a read-only mark on the wire: <c>audit_log</c>, <c>find_folder</c>,
/// <c>wait_for_result</c>, <c>list_contacts</c> and <c>read_contacts</c>. <c>T1/McpToolWriteClassificationTests</c> fails until it
/// names every tool the server has and no other. Until then a new tool is <see cref="McpToolEffect.Unclassified"/>, and refused
/// like one that writes.
/// </para>
/// <para>
/// Read-only means that nothing outside the server changes, not only that no mail is written. A tool that puts a window over
/// somebody's work, or marks a mail as read, changes their machine, so the three tools that show something in Outlook are
/// <see cref="McpToolEffect.Writes"/>.
/// </para>
/// </summary>
public static class McpToolWriteClassification
{
    /// <summary>Every tool the server declares, by its wire name.</summary>
    public static IReadOnlyDictionary<string, McpToolClassification> Tools { get; } =
        new Dictionary<string, McpToolClassification>(StringComparer.Ordinal)
        {
            ["search"] = new(McpToolEffect.ReadOnly,
                "queries the Windows Search index and sweeps Outlook folders by reading them; its cache is in-process"),
            ["thread"] = new(McpToolEffect.ReadOnly,
                "reads a conversation from the index or through Outlook"),
            ["read"] = new(McpToolEffect.ReadOnly,
                "reads one item's properties and body; reads UnRead and never sets it"),
            ["list_accounts"] = new(McpToolEffect.ReadOnly,
                "reads the profile's accounts and stores"),
            ["list_folders"] = new(McpToolEffect.ReadOnly,
                "walks a folder tree by reading it (a read-only lookup never creates a folder since Q84)"),
            ["find_folder"] = new(McpToolEffect.ReadOnly,
                "walks folder trees by reading them and returns candidates; it never acts (Q136 (ii))"),
            ["list_signatures"] = new(McpToolEffect.ReadOnly,
                "reads the signature directory and the profile's signature registry values"),
            ["outlook_health"] = new(McpToolEffect.ReadOnly,
                "reads store and index state; may start Outlook, never changes it"),
            ["audit_log"] = new(McpToolEffect.ReadOnly,
                "reads the server's own audit log, changes nothing; never touches Outlook (Q93)"),
            ["wait_for_result"] = new(McpToolEffect.ReadOnly,
                "waits for a call that was let through itself, and gives its result; it starts nothing (265)"),
            ["list_contacts"] = new(McpToolEffect.ReadOnly,
                "reads the tables of the contacts folders; it opens no contact"),
            ["read_contacts"] = new(McpToolEffect.ReadOnly,
                "reads the fields of contacts"),

            ["save_attachment"] = new(McpToolEffect.Writes,
                "writes the attachment to a file on disk"),
            ["move_mail"] = new(McpToolEffect.Writes,
                "moves items between folders (it creates none since Q134 (i))"),
            ["create_folder"] = new(McpToolEffect.Writes,
                "creates a mail folder (Q134 (i))"),
            ["archive_mail"] = new(McpToolEffect.Writes,
                "moves items to the Archive folder, creating it if it is missing"),
            ["manage_signature"] = new(McpToolEffect.Writes,
                "creates, updates or deletes signature files and the profile registry values that select them"),
            ["open_in_outlook"] = new(McpToolEffect.Writes,
                "opens an item in an Outlook window - which marks an unread item read - over the user's work"),
            ["goto_folder"] = new(McpToolEffect.Writes,
                "changes the folder the user's Outlook window shows"),
            ["show_search_results"] = new(McpToolEffect.Writes,
                "runs a search in the user's Outlook window, replacing what it shows"),
            ["new_draft"] = new(McpToolEffect.Writes, "creates a draft"),
            ["reply_draft"] = new(McpToolEffect.Writes, "creates a reply draft"),
            ["replyall_draft"] = new(McpToolEffect.Writes, "creates a reply-all draft"),
            ["forward_draft"] = new(McpToolEffect.Writes, "creates a forward draft"),
            ["update_draft"] = new(McpToolEffect.Writes, "rewrites an existing draft"),
            ["discard_draft"] = new(McpToolEffect.Writes, "moves a draft to Deleted Items"),
            ["send"] = new(McpToolEffect.Writes, "sends mail"),
            ["fix_search"] = new(McpToolEffect.Writes,
                "moves mails Windows cannot read, restarts the Windows Search service, sets an account's offline period, or leaves a mailbox out of searches (260)"),
            ["change_contacts"] = new(McpToolEffect.Writes, "creates, changes, moves and deletes contacts"),
            ["undo_contact_changes"] = new(McpToolEffect.Writes, "puts back what a run of change_contacts did"),
        };

    /// <summary>The words every refusal starts with, for the T1 tests and for somebody who searches a run's log.</summary>
    public const string Refused = "WRITE-CAPABLE MCP TOOL REFUSED";

    /// <summary>What <paramref name="tool"/> can do, or <see cref="McpToolEffect.Unclassified"/>.</summary>
    public static McpToolEffect Classify(string? tool)
    {
        return tool != null && Tools.TryGetValue(tool, out McpToolClassification? entry)
            ? entry.Effect
            : McpToolEffect.Unclassified;
    }

    /// <summary>
    /// The refusal of a <c>tools/call</c> under <paramref name="posture"/>, or null to send it. On a read-only machine only a tool
    /// that is classified as reading goes out; one that is in no list, or misspelled, does not. Under any other posture nothing
    /// is refused here: a test machine may be written to, and a run without Outlook has its own refusals.
    /// </summary>
    public static string? RefusalFor(StdioWritePosture posture, string? tool)
    {
        if (posture != StdioWritePosture.ReadOnly)
        {
            return null;
        }

        McpToolEffect effect = Classify(tool);
        if (effect == McpToolEffect.ReadOnly)
        {
            return null;
        }

        string what = effect == McpToolEffect.Writes
            ? "'" + tool + "' is classified write-capable (" + Tools[tool!].Why + ")"
            : "'" + (tool ?? "(no tool name)") + "' is not classified at all, and a tool nobody has shown to be read-only "
                + "is refused like a write";
        return Refused + " before it was sent: " + what + ". This process is a live run on a READ-ONLY machine - "
            + "its live-test settings declare a profile that may write nothing (see LiveWriteAccess), which is the "
            + "maintainer's workstation - so the test-side client sends only tools classified read-only in "
            + nameof(McpToolWriteClassification) + ". A test that needs this tool runs on a test guest. A NEW read-only "
            + "tool is classified there, with its reason, never by loosening this gate.";
    }
}
