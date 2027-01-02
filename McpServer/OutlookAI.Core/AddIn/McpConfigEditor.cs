// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Puts OutlookAI's mail server into the text of a project's <c>.mcp.json</c>, for the button in OutlookAI Settings. The file is
    /// committed to source control and can hold other servers and settings, which must all survive:
    ///  - a file that does not parse is refused and never edited, because a rewrite would lose what is in it;
    ///  - only our own entry is written, and every other byte is copied through;
    ///  - the result is parsed again and compared with the original (our command reads back, and no other server or top-level
    ///    setting came or went) before the caller may write it.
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

        /// <summary>
        /// The installed server's path in a form that is right on every PC: Claude Code expands <c>${VAR}</c> and
        /// <c>${VAR:-default}</c> in <c>command</c>, <c>args</c> and <c>env</c>, so a teammate who gets this file has the path in
        /// their own profile. With forward slashes, which Windows takes and JSON needs no escape for.
        /// </summary>
        public const string PortableInstalledCommand =
            "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe";

        // ===== Environment-variable references =====

        /// <summary>
        /// Expands <c>${VAR}</c> and <c>${VAR:-default}</c> as Claude Code does. Anything else, a bare <c>$</c> or an unterminated
        /// <c>${</c>, is text and stays as it is. <paramref name="lookup"/> gives null or "" for a variable that is not set.
        /// </summary>
        public static string ExpandEnvironmentReferences(string? value, Func<string, string?> lookup)
        {
            if (value == null || value.Length == 0 || value.IndexOf("${", StringComparison.Ordinal) < 0)
                return value ?? "";

            var sb = new StringBuilder(value.Length);
            int i = 0;
            while (i < value.Length)
            {
                if (value[i] != '$' || i + 1 >= value.Length || value[i + 1] != '{')
                {
                    sb.Append(value[i]);
                    i++;
                    continue;
                }

                int close = value.IndexOf('}', i + 2);
                if (close < 0)
                {
                    // Unterminated: text, with everything after it.
                    sb.Append(value, i, value.Length - i);
                    break;
                }

                string inner = value.Substring(i + 2, close - i - 2);
                string name = inner;
                string fallback = "";
                int marker = inner.IndexOf(":-", StringComparison.Ordinal);
                if (marker >= 0)
                {
                    name = inner.Substring(0, marker);
                    fallback = inner.Substring(marker + 2);
                }

                if (name.Length == 0)
                {
                    // "${}" names nothing, so it is text too.
                    sb.Append(value, i, close - i + 1);
                    i = close + 1;
                    continue;
                }

                string resolved = "";
                try { resolved = lookup(name) ?? ""; }
                catch (Exception ex) when (!(ex is OutOfMemoryException)) { System.Diagnostics.Debug.WriteLine("env lookup: " + ex.Message); }

                sb.Append(resolved.Length > 0 ? resolved : fallback);
                i = close + 1;
            }

            return sb.ToString();
        }

        /// <summary>Whether a value has a <c>${...}</c> for Claude Code to expand.</summary>
        public static bool ContainsEnvironmentReference(string value)
        {
            return !string.IsNullOrEmpty(value) && value.IndexOf("${", StringComparison.Ordinal) >= 0;
        }

        /// <summary>Looks variables up in this process's environment; "" for one that is not set.</summary>
        public static Func<string, string> ProcessEnvironmentLookup()
        {
            return name =>
            {
                try { return Environment.GetEnvironmentVariable(name) ?? ""; }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("env read: " + ex.Message);
                    return "";
                }
            };
        }

        /// <summary>
        /// What to register for a server's executable: <see cref="PortableInstalledCommand"/> where that means exactly this file on
        /// this PC, and otherwise the path itself, as for a developer's build or an install in another folder.
        /// </summary>
        public static string PreferredCommand(string resolvedServerPath, Func<string, string> lookup)
        {
            if (string.IsNullOrEmpty(resolvedServerPath))
                return "";
            return SamePath(ExpandEnvironmentReferences(PortableInstalledCommand, lookup), resolvedServerPath)
                ? PortableInstalledCommand
                : resolvedServerPath;
        }

        /// <summary>Whether two paths name the same file, whatever the case and the kind of slash.</summary>
        public static bool SamePath(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b))
                return false;
            try
            {
                return string.Equals(
                    Path.GetFullPath(a).TrimEnd('\\'),
                    Path.GetFullPath(b).TrimEnd('\\'),
                    StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex)
            {
                // Not a path Windows can take apart, so the texts are compared.
                System.Diagnostics.Debug.WriteLine("path compare: " + ex.Message);
                return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            }
        }

        /// <summary>
        /// Whether a file that is there read back without content. That is no empty project: Claude Code rewrites this file too, by
        /// emptying it and then writing it, and we open it with <c>FileShare.ReadWrite</c>, so a read can fall between the two. A new
        /// document written over it would cost the user everything else in the file. Only a file that is not there may be made new.
        /// </summary>
        public static bool ExistsButReadsEmpty(bool fileExists, string raw)
        {
            return fileExists && (raw == null || raw.Trim().Length == 0);
        }

        // ===== Rendering =====

        /// <summary>The entry on one line, to put into a file that somebody else laid out.</summary>
        public static string RenderEntryInline(string command)
        {
            return "{ \"type\": \"stdio\", \"command\": \"" + JsonText.Escape(command)
                   + "\", \"args\": [], \"env\": {} }";
        }

        /// <summary>A whole new <c>.mcp.json</c>, laid out for reading and with LF line ends, because it is normally committed.</summary>
        public static string RenderNewProjectDocument(string command)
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

        // ===== Builders =====

        /// <summary>
        /// The content of a project's <c>.mcp.json</c> with our server in it. Everything else in <paramref name="raw"/> survives byte
        /// for byte. Without a file (<paramref name="fileExists"/> false) it is a new document. A file that does not parse is refused
        /// with an <paramref name="error"/>, and so is one that exists and reads empty (<see cref="ExistsButReadsEmpty"/>).
        ///
        /// An <c>outlookai</c> entry that names this command already stays as it is; one that names something else is replaced whole.
        /// </summary>
        public static bool TryBuildProjectConfig(
            string raw, bool fileExists, string command, out string updated, out string error)
        {
            return TryBuildConfigWithServer(raw, fileExists, command, out updated, out error);
        }

        /// <summary>The work of <see cref="TryBuildProjectConfig"/>.</summary>
        private static bool TryBuildConfigWithServer(
            string raw, bool fileExists, string command,
            out string updated, out string error)
        {
            updated = "";
            error = "";

            if (string.IsNullOrEmpty(command))
            {
                error = "no server executable was resolved";
                return false;
            }

            raw = raw ?? "";
            string candidate;

            if (ExistsButReadsEmpty(fileExists, raw))
            {
                // A failed read, and not an empty project.
                error = "the file exists but read back empty, which usually means another program is rewriting it right now";
                return false;
            }

            if (raw.Trim().Length == 0)
            {
                candidate = RenderNewProjectDocument(command);
            }
            else
            {
                if (!TryValidateJsonObject(raw, out error))
                    return false;

                string entry = RenderEntryInline(command);
                int serversStart, serversEnd;

                if (!TryFindTopLevelValueSpan(raw, ServersProperty, out serversStart, out serversEnd))
                {
                    // No mcpServers yet: the whole property goes in, with the file's own indentation.
                    int brace = raw.IndexOf('{');
                    if (brace < 0)
                    {
                        error = "the file is not a JSON object";
                        return false;
                    }
                    string lead = LeadingLayoutAfter(raw, brace);
                    string separator = HasAnyContentAfterBrace(raw, brace) ? "," : "";
                    candidate = raw.Substring(0, brace + 1)
                              + lead + "\"" + ServersProperty + "\": { \"" + ServerName + "\": " + entry + " }" + separator
                              + raw.Substring(brace + 1);
                }
                else if (raw[serversStart] != '{')
                {
                    error = "the mcpServers setting is not an object";
                    return false;
                }
                else
                {
                    int memberStart, valueStart, valueEnd;
                    if (TryFindMemberSpan(raw, serversStart, ServerName, out memberStart, out valueStart, out valueEnd))
                    {
                        // An entry that names this command already stays as it is, so that the button makes no difference in a file under
                        // source control.
                        string existing;
                        candidate = TryReadServerCommand(raw, out existing)
                                    && string.Equals(existing, command, StringComparison.Ordinal)
                            ? raw
                            : raw.Substring(0, valueStart)
                              + RenderEntryInline(command)
                              + raw.Substring(valueEnd);
                    }
                    else
                    {
                        string lead = LeadingLayoutAfter(raw, serversStart);
                        string separator = IsEmptyObject(raw, serversStart) ? "" : ",";
                        candidate = raw.Substring(0, serversStart + 1)
                                  + lead + "\"" + ServerName + "\": " + entry + separator
                                  + raw.Substring(serversStart + 1);
                    }
                }
            }

            if (!VerifyAddition(raw, candidate, command, out error))
                return false;

            updated = candidate;
            return true;
        }

        // ===== Verification: nothing is written until this passes =====

        private static bool VerifyAddition(string raw, string candidate, string command, out string error)
        {
            error = "";

            if (!TryValidateJsonObject(candidate, out error))
            {
                error = "the updated file did not parse back (" + error + ")";
                return false;
            }

            string readBack;
            if (!TryReadServerCommand(candidate, out readBack) || !string.Equals(readBack, command, StringComparison.Ordinal))
            {
                error = "the updated file does not name the server";
                return false;
            }

            var expectedServers = ListServerNames(raw);
            if (!expectedServers.Contains(ServerName))
                expectedServers.Add(ServerName);
            if (!SameMultiset(expectedServers, ListServerNames(candidate)))
            {
                error = "the update would have changed which MCP servers are configured";
                return false;
            }

            var expectedKeys = ListTopLevelKeys(raw);
            if (!expectedKeys.Contains(ServersProperty))
                expectedKeys.Add(ServersProperty);
            if (!SameMultiset(expectedKeys, ListTopLevelKeys(candidate)))
            {
                error = "the update would have changed the top-level settings";
                return false;
            }

            return true;
        }

        /// <summary>
        /// Whether two lists hold the same names, each as often. Every write rests on this check, so a name that stands twice counts
        /// twice: with the count and <c>Contains</c> alone, <c>[a, a, b]</c> and <c>[a, b, b]</c> would be equal. The order may
        /// differ, because our entry goes in at the front.
        /// </summary>
        public static bool SameMultiset(List<string> expected, List<string> actual)
        {
            if (expected == null || actual == null)
                return ReferenceEquals(expected, actual);
            if (expected.Count != actual.Count)
                return false;

            var remaining = new List<string>(actual);
            foreach (string name in expected)
            {
                int at = remaining.IndexOf(name);
                if (at < 0)
                    return false;
                remaining.RemoveAt(at);
            }
            return true;
        }

        // ===== Readers =====

        /// <summary>
        /// <c>mcpServers.outlookai.command</c>, or false when there is no such string, or when the text is no JSON on the way to it.
        /// </summary>
        public static bool TryReadServerCommand(string json, out string command)
        {
            command = "";
            if (string.IsNullOrEmpty(json))
                return false;

            int serversStart, serversEnd;
            if (!TryFindTopLevelValueSpan(json, ServersProperty, out serversStart, out serversEnd))
                return false;
            if (json[serversStart] != '{')
                return false;

            int memberStart, entryStart, entryEnd;
            if (!TryFindMemberSpan(json, serversStart, ServerName, out memberStart, out entryStart, out entryEnd))
                return false;
            if (json[entryStart] != '{')
                return false;

            int commandMember, commandStart, commandEnd;
            if (!TryFindMemberSpan(json, entryStart, AddInServerContract.CommandProperty, out commandMember, out commandStart, out commandEnd))
                return false;
            if (json[commandStart] != '"')
                return false;

            int end;
            if (!JsonTree.TryReadString(json, commandStart, out command, out end))
            {
                command = "";
                return false;
            }
            return true;
        }

        /// <summary>The names under <c>mcpServers</c>; empty when it is absent or no object.</summary>
        public static List<string> ListServerNames(string json)
        {
            var names = new List<string>();
            if (string.IsNullOrEmpty(json))
                return names;

            int serversStart, serversEnd;
            if (!TryFindTopLevelValueSpan(json, ServersProperty, out serversStart, out serversEnd))
                return names;
            if (json[serversStart] != '{')
                return names;

            return ListMemberNames(json, serversStart);
        }

        /// <summary>The names of the top-level properties; empty when the text is no JSON object.</summary>
        public static List<string> ListTopLevelKeys(string json)
        {
            var names = new List<string>();
            if (string.IsNullOrEmpty(json))
                return names;
            int brace = SkipWhitespace(json, 0);
            if (brace >= json.Length || json[brace] != '{')
                return names;
            return ListMemberNames(json, brace);
        }

        private static List<string> ListMemberNames(string json, int objectStart)
        {
            var names = new List<string>();
            int i = SkipWhitespace(json, objectStart + 1);
            string name;
            int memberStart, valueStart, valueEnd;
            while (TryNextMember(json, ref i, out name, out memberStart, out valueStart, out valueEnd))
                names.Add(name);
            return names;
        }

        // ===== Member walking =====

        /// <summary>
        /// Where a direct member of the object at <paramref name="objectStart"/> stands: <paramref name="memberStart"/> is the opening
        /// quote of its name, and its value goes from <paramref name="valueStart"/> up to <paramref name="valueEnd"/>. Each value
        /// before it is skipped whole, so a key of that name deeper down is not taken for it.
        /// </summary>
        public static bool TryFindMemberSpan(
            string json, int objectStart, string name,
            out int memberStart, out int valueStart, out int valueEnd)
        {
            memberStart = -1;
            valueStart = -1;
            valueEnd = -1;
            if (string.IsNullOrEmpty(json) || objectStart < 0 || objectStart >= json.Length || json[objectStart] != '{')
                return false;

            int i = SkipWhitespace(json, objectStart + 1);
            string key;
            int ms, vs, ve;
            while (TryNextMember(json, ref i, out key, out ms, out vs, out ve))
            {
                if (key == name)
                {
                    memberStart = ms;
                    valueStart = vs;
                    valueEnd = ve;
                    return true;
                }
            }
            return false;
        }

        /// <summary>Where the value of a top-level property stands.</summary>
        public static bool TryFindTopLevelValueSpan(string json, string key, out int valueStart, out int valueEnd)
        {
            valueStart = -1;
            valueEnd = -1;
            if (string.IsNullOrEmpty(json))
                return false;

            int brace = SkipWhitespace(json, 0);
            if (brace >= json.Length || json[brace] != '{')
                return false;

            int memberStart;
            return TryFindMemberSpan(json, brace, key, out memberStart, out valueStart, out valueEnd);
        }

        /// <summary>
        /// Reads the member at <paramref name="i"/> and goes on past its comma. False at the object's closing brace, and also on
        /// anything malformed, which cannot be there: every text was validated first.
        /// </summary>
        private static bool TryNextMember(
            string json, ref int i,
            out string name, out int memberStart, out int valueStart, out int valueEnd)
        {
            name = "";
            memberStart = -1;
            valueStart = -1;
            valueEnd = -1;

            if (i >= json.Length || json[i] != '"')
                return false;

            int keyEnd;
            if (!JsonTree.TryReadString(json, i, out name, out keyEnd))
                return false;

            memberStart = i;

            int colon = SkipWhitespace(json, keyEnd);
            if (colon >= json.Length || json[colon] != ':')
                return false;

            valueStart = SkipWhitespace(json, colon + 1);
            if (valueStart >= json.Length)
                return false;

            if (!JsonTree.TrySkipValue(json, valueStart, out valueEnd))
                return false;

            int next = SkipWhitespace(json, valueEnd);
            i = (next < json.Length && json[next] == ',') ? SkipWhitespace(json, next + 1) : next;
            return true;
        }

        /// <summary>Whether the object at <paramref name="objectStart"/> has no members.</summary>
        public static bool IsEmptyObject(string json, int objectStart)
        {
            int i = SkipWhitespace(json, objectStart + 1);
            return i < json.Length && json[i] == '}';
        }

        /// <summary>
        /// The white space after an opening brace when it goes over a line: the file's own indentation for a first member, which a new
        /// one gets too. "" when the object stands on one line.
        /// </summary>
        private static string LeadingLayoutAfter(string json, int brace)
        {
            int i = brace + 1;
            int start = i;
            while (i < json.Length && char.IsWhiteSpace(json[i]))
                i++;
            string run = json.Substring(start, i - start);
            return run.IndexOf('\n') >= 0 ? run : "";
        }

        /// <summary>Whether anything but the closing brace comes after <paramref name="brace"/>.</summary>
        public static bool HasAnyContentAfterBrace(string raw, int brace)
        {
            for (int i = brace + 1; i < raw.Length; i++)
            {
                char c = raw[i];
                if (char.IsWhiteSpace(c))
                    continue;
                return c != '}';
            }
            return false;
        }

        private static int SkipWhitespace(string json, int i)
        {
            return JsonTree.SkipWhitespace(json, i);
        }

        /// <summary>
        /// Whether <paramref name="text"/> is one complete JSON object and nothing else. Strict, because every write rests on it, and
        /// what walks the members above relies on it.
        /// </summary>
        public static bool TryValidateJsonObject(string text, out string error)
        {
            error = "";
            if (string.IsNullOrEmpty(text))
            {
                error = "the file is empty";
                return false;
            }

            int i = SkipWhitespace(text, 0);
            if (i >= text.Length || text[i] != '{')
            {
                error = "the file is not a JSON object";
                return false;
            }

            int end;
            if (!JsonTree.TrySkipValue(text, i, out end))
            {
                error = "the file is not well-formed JSON";
                return false;
            }

            if (SkipWhitespace(text, end) != text.Length)
            {
                error = "the file has trailing content after the JSON object";
                return false;
            }

            return true;
        }
    }
}
