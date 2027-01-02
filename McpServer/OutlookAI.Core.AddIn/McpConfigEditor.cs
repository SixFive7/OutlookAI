// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Puts OutlookAI's mail server into the text of a project's <c>.mcp.json</c>, for the button in OutlookAI Settings. The file is
    /// committed to source control and can hold other servers and settings, which must all survive. So our entry is only ever put in
    /// where there is none, and every other character stays. A file that does not parse is refused, and so is one in which the name
    /// stands for another program: that entry is somebody's own.
    /// Takes text and gives text: no file, registry or Outlook. The add-in compiles this on .NET Framework and the mail server on
    /// .NET 11, so it uses neither <c>JavaScriptSerializer</c> nor <c>System.Text.Json</c>, which each has alone.
    /// </summary>
    public static class McpConfigEditor
    {
        /// <summary>The name of OutlookAI's entry under <c>mcpServers</c>, the same as in every app.</summary>
        public const string ServerName = AddInServerContract.ServerName;

        /// <summary>The top-level object that holds the servers.</summary>
        public const string ServersProperty = AddInServerContract.ServersProperty;

        /// <summary>The file's name, at the root of the project's folder.</summary>
        public const string ProjectConfigFileName = ".mcp.json";

        private const string LocalAppData = "${LOCALAPPDATA}";

        /// <summary>
        /// The installed server's path in a form that is right on every PC: Claude Code expands <c>${VAR}</c> in a <c>command</c>, so a
        /// teammate who gets this file has the path in their own profile. With forward slashes, which Windows takes and JSON needs no
        /// escape for.
        /// </summary>
        public const string PortableInstalledCommand = LocalAppData + "/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe";

        /// <summary>Whether a command names a file in the profile of whoever reads it.</summary>
        public static bool IsPortable(string command)
        {
            return command.StartsWith(LocalAppData, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// What to register for a server's program: <see cref="PortableInstalledCommand"/> where that means exactly this file on
        /// this PC, and otherwise the path itself, as for a developer's build or an install in another folder.
        /// </summary>
        /// <param name="serverPath">The program.</param>
        /// <param name="localAppData">What LOCALAPPDATA stands for on this PC.</param>
        public static string PreferredCommand(string serverPath, string localAppData)
        {
            return Starts(PortableInstalledCommand, serverPath, localAppData) ? PortableInstalledCommand : serverPath;
        }

        /// <summary>Whether a command in an entry starts the program at <paramref name="serverPath"/>, whatever the case and the kind of slash.</summary>
        private static bool Starts(string command, string serverPath, string localAppData)
        {
            string path = IsPortable(command) ? localAppData + command.Substring(LocalAppData.Length) : command;
            try
            {
                return path.Length > 0 && string.Equals(Path.GetFullPath(path), Path.GetFullPath(serverPath), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is IOException)
            {
                // No path that Windows knows, so not this program.
                return false;
            }
        }

        /// <summary>
        /// The content of a project's <c>.mcp.json</c> with our server in it: a new document where <paramref name="raw"/> is blank, and
        /// <paramref name="raw"/> itself where it has an entry that starts this program, in whatever form and with whatever beside it.
        /// </summary>
        /// <param name="raw">What the file holds.</param>
        /// <param name="serverPath">The mail server's program.</param>
        /// <param name="localAppData">What LOCALAPPDATA stands for on this PC.</param>
        /// <param name="updated">What the file has to hold.</param>
        /// <param name="command">The command of our entry in it, or of the one that is in the way.</param>
        /// <param name="error">Why the file is refused: the end of a sentence, without its full stop.</param>
        public static bool TryBuildProjectConfig(string raw, string serverPath, string localAppData, out string updated, out string command, out string error)
        {
            updated = "";
            error = "";
            command = PreferredCommand(serverPath, localAppData);

            if (raw.Trim().Length == 0)
            {
                updated = NewDocument(command);
                return true;
            }

            object? root;
            try
            {
                root = JsonTree.Parse(raw);
            }
            catch (FormatException ex)
            {
                error = "it is no JSON that OutlookAI can read (" + ex.Message.TrimEnd('.') + ")";
                return false;
            }

            if (!(root is Dictionary<string, object?> settings))
            {
                error = "it is no JSON object";
                return false;
            }

            string entry = "\"" + ServerName + "\": { \"type\": \"stdio\", \"command\": \"" + JsonText.Escape(command) + "\", \"args\": [], \"env\": {} }";
            if (!settings.TryGetValue(ServersProperty, out object? value))
            {
                updated = WithFirstMember(raw, raw.IndexOf('{'), "\"" + ServersProperty + "\": { " + entry + " }");
                return true;
            }

            if (!(value is Dictionary<string, object?> servers))
            {
                error = "its " + ServersProperty + " setting is no object";
                return false;
            }

            if (!servers.TryGetValue(ServerName, out object? ours))
            {
                updated = WithFirstMember(raw, ValueOf(raw, ServersProperty), entry);
                return true;
            }

            command = JsonTree.Text(ours, AddInServerContract.CommandProperty) ?? "";
            if (Starts(command, serverPath, localAppData))
            {
                updated = raw;
                return true;
            }

            error = "it has an entry \"" + ServerName + "\" already, which starts "
                + (command.Length > 0 ? "another program: " + command : "no program on this PC") + ". Take that entry out of the file first, then add the mail server again";
            return false;
        }

        /// <summary>A whole new <c>.mcp.json</c>, laid out for reading and with LF line ends, because it is normally committed.</summary>
        private static string NewDocument(string command)
        {
            return "{\n"
                 + "  \"" + ServersProperty + "\": {\n"
                 + "    \"" + ServerName + "\": {\n"
                 + "      \"type\": \"stdio\",\n"
                 + "      \"command\": \"" + JsonText.Escape(command) + "\",\n"
                 + "      \"args\": [],\n"
                 + "      \"env\": {}\n"
                 + "    }\n"
                 + "  }\n"
                 + "}\n";
        }

        /// <summary>
        /// Where the value of a top-level property begins, in the text of an object that has it. Where the name stands twice it is the
        /// last, which is the one that <see cref="JsonTree.Parse"/> and Claude Code read.
        /// </summary>
        private static int ValueOf(string json, string name)
        {
            int found = -1;
            int i = JsonTree.SkipWhitespace(json, json.IndexOf('{') + 1);
            while (JsonTree.TryReadString(json, i, out string key, out int end))
            {
                int colon = JsonTree.SkipWhitespace(json, end);
                int value = JsonTree.SkipWhitespace(json, colon + 1);
                if (key == name)
                    found = value;
                JsonTree.TrySkipValue(json, value, out end);
                // Past the comma, or at the brace that closes the object.
                i = JsonTree.SkipWhitespace(json, end);
                if (json[i] == ',')
                    i = JsonTree.SkipWhitespace(json, i + 1);
            }

            return found;
        }

        /// <summary>
        /// Puts a member first in the object that opens at <paramref name="brace"/>. Where its members stand on lines of their own the
        /// new one does too, with their indentation.
        /// </summary>
        private static string WithFirstMember(string json, int brace, string member)
        {
            int first = JsonTree.SkipWhitespace(json, brace + 1);
            string layout = json.Substring(brace + 1, first - brace - 1);
            return json.Substring(0, brace + 1) + (layout.Contains("\n") ? layout : "") + member + (json[first] == '}' ? "" : ",") + json.Substring(brace + 1);
        }
    }
}
