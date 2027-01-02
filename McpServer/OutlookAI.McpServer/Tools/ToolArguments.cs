// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OutlookAI.Core.Mapi;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// Holds the arguments of every call against the tool's own input schema, before the tool runs. What does not fit is an
/// InvalidArgument error that names the argument and says what it takes.
/// <para>
/// The SDK would pass over a name the tool does not have, so that search with <c>folderId</c> for <c>folder_id</c>
/// answers from every mailbox and a draft with <c>attachment</c> is made without the file. And to a missing argument, a
/// null or a value of another type it answers "An error occurred invoking 'search'." and no more.
/// </para>
/// <para>
/// Two things can mean only one thing and are put right: an argument that is null was left out, and one value where a
/// list is taken is a list of one.
/// </para>
/// </summary>
internal static class ToolArguments
{
    /// <summary>The call-tool filter (registered in <see cref="ServerHost"/>).</summary>
    internal static McpRequestHandler<CallToolRequestParams, CallToolResult> Filter(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next)
    {
        return async (context, cancellationToken) =>
        {
            string? refusal = context is { MatchedPrimitive: McpServerTool tool, Params: { } call }
                ? Refusal(tool.ProtocolTool, call.Arguments ??= new Dictionary<string, JsonElement>())
                : null;
            return refusal != null
                ? OutlookTools.ArgumentError(refusal)
                : await next(context, cancellationToken).ConfigureAwait(false);
        };
    }

    /// <summary>
    /// Why <paramref name="tool"/> cannot take <paramref name="arguments"/>, every fault in one text, or null when it can.
    /// What is put right is put right in <paramref name="arguments"/>.
    /// </summary>
    internal static string? Refusal(Tool tool, IDictionary<string, JsonElement> arguments)
    {
        string? retired = RetiredArguments.Refusal(tool.Name, arguments);
        if (retired != null)
        {
            return retired;
        }

        JsonElement properties = tool.InputSchema.GetProperty("properties");
        foreach ((string name, JsonElement value) in arguments.ToList())
        {
            if (value.ValueKind == JsonValueKind.Null || RetiredArguments.Has(tool.Name, name))
            {
                arguments.Remove(name);
            }
            else if (properties.TryGetProperty(name, out JsonElement schema)
                && TypesOf(schema).Contains("array")
                && value.ValueKind != JsonValueKind.Array
                && !Faults(name, schema.GetProperty("items"), value).Any())
            {
                arguments[name] = JsonSerializer.SerializeToElement(new[] { value });
            }
        }

        string faults = string.Join(" ", MemberFaults(tool.Name, string.Empty, tool.InputSchema, arguments));
        return faults.Length == 0 ? null : faults + " Nothing was done.";
    }

    /// <summary>What is wrong with one value, which the text calls <paramref name="where"/>, and with everything in it.</summary>
    private static IEnumerable<string> Faults(string where, JsonElement schema, JsonElement value)
    {
        string[] types = TypesOf(schema);
        if (types.Length > 0 && !types.Any(type => Fits(type, value)))
        {
            return [$"{where} has to be {Wanted(schema)}, not {Given(value)}."];
        }

        return value.ValueKind switch
        {
            JsonValueKind.Array when schema.TryGetProperty("items", out JsonElement items) =>
                value.EnumerateArray().SelectMany((item, index) => Faults($"{where}[{index}]", items, item)),
            JsonValueKind.Object when schema.TryGetProperty("properties", out _) =>
                // A name that stands in it twice has its last value, as it has for the tool.
                MemberFaults(where, where + ".", schema, value.Deserialize<Dictionary<string, JsonElement>>()!),
            _ => [],
        };
    }

    /// <summary>What is wrong with the members of an object: a name it does not have, one it needs, and each value.</summary>
    private static IEnumerable<string> MemberFaults(
        string owner, string prefix, JsonElement schema, IDictionary<string, JsonElement> members)
    {
        JsonElement properties = schema.GetProperty("properties");
        string[] known = [.. properties.EnumerateObject().Select(property => property.Name)];
        string[] needed = schema.TryGetProperty("required", out JsonElement required)
            ? [.. required.EnumerateArray().Select(name => name.GetString()!)] : [];
        foreach ((string name, JsonElement value) in members.Where(member => member.Value.ValueKind != JsonValueKind.Null || !needed.Contains(member.Key)))
        {
            if (properties.TryGetProperty(name, out JsonElement own))
            {
                foreach (string fault in Faults(prefix + name, own, value))
                {
                    yield return fault;
                }
            }
            else
            {
                string? meant = Array.Find(known, other => string.Equals(Plain(other), Plain(name), StringComparison.OrdinalIgnoreCase));
                yield return $"{owner} has no '{name}': it " + (meant != null ? $"is called '{meant}'."
                    : known.Length > 0 ? $"takes {string.Join(", ", known)}." : "takes no arguments.");
            }
        }

        // The schema lets every text be null, also one that is required, and a null there is no value.
        foreach (string name in needed.Where(name => !members.TryGetValue(name, out JsonElement value) || value.ValueKind == JsonValueKind.Null))
        {
            yield return $"{owner} needs {name}, {Wanted(properties.GetProperty(name))}.";
        }
    }

    /// <summary>A name without what people get wrong in one: folderId is folder_id, and attachment is attachments.</summary>
    private static string Plain(string name) => name.Replace("_", string.Empty, StringComparison.Ordinal).TrimEnd('s', 'S');

    private static string[] TypesOf(JsonElement schema)
    {
        return schema.ValueKind != JsonValueKind.Object || !schema.TryGetProperty("type", out JsonElement type) ? []
            : type.ValueKind == JsonValueKind.String ? [type.GetString()!]
            : [.. type.EnumerateArray().Select(one => one.GetString()!)];
    }

    /// <summary>Whether the tool can be given this value for this type. A whole number may stand in a text, as the SDK takes it too.</summary>
    private static bool Fits(string type, JsonElement value)
    {
        return (type, value.ValueKind) switch
        {
            ("string", JsonValueKind.String) => true,
            ("boolean", JsonValueKind.True or JsonValueKind.False) => true,
            ("integer", JsonValueKind.Number) => value.TryGetInt32(out _),
            ("integer", JsonValueKind.String) =>
                int.TryParse(value.GetString(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out _),
            ("array", JsonValueKind.Array) => true,
            ("object", JsonValueKind.Object) => true,
            ("null", JsonValueKind.Null) => true,
            _ => false,
        };
    }

    /// <summary>What a schema asks for, in words.</summary>
    private static string Wanted(JsonElement schema)
    {
        return TypesOf(schema).FirstOrDefault() switch
        {
            "string" => "a text",
            "boolean" => "true or false",
            "integer" => "a whole number",
            "array" => TypesOf(schema.GetProperty("items")).Contains("string") ? "a list of texts" : "a list of objects",
            _ => "an object",
        };
    }

    /// <summary>What was given instead, in words: a number, true, false and null as they came, and of the rest what it is.</summary>
    private static string Given(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.String => "a text",
            JsonValueKind.Array => "a list",
            JsonValueKind.Object => "an object",
            _ => value.GetRawText(),
        };
    }
}

/// <summary>
/// Arguments that an earlier release took. A call with one is refused like one with any other name the tool does not
/// have, but told what to pass instead, and for a folder with the find_folder call that gets its ID.
/// <para>
/// <c>exhaustive</c> and <c>resume_token</c> asked search for a scan of every folder, which there is not any more.
/// <c>exhaustive: false</c> asks for an ordinary search and gets one.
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
            ["manage_signature"] = new[] { "set_default_for" },
        };

    /// <summary>Whether <paramref name="tool"/> took <paramref name="argument"/> once. One that <see cref="Refusal"/> lets go by asks for nothing.</summary>
    internal static bool Has(string tool, string argument)
    {
        return ByTool.TryGetValue(tool, out IReadOnlyList<string>? retired) && retired.Contains(argument, StringComparer.Ordinal);
    }

    /// <summary>
    /// The refusal for a call to <paramref name="tool"/> with <paramref name="arguments"/>, or null when it passes no
    /// retired argument.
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

        if (argument == "set_default_for")
        {
            return tool + " no longer takes 'set_default_for' - it is called 'default_for' now, and needs all of profile, account "
                + "and scope: list_signatures gives the profile and the account, and scope is new, reply or both.";
        }

        string opening = tool + " no longer takes '" + argument + "' - it was removed when folders and stores became "
            + "addressed by ID; names and paths are for display only. ";
        switch (argument)
        {
            case "folder":
                return opening + OutlookIds.FindFolderPointer(value) + " Then pass it as folder_id.";
            case "store":
                return opening + (tool == "move_mail"
                    ? "Leave it out: move_mail's folder_id names its store."
                    : "List the stores with list_accounts and pass the store's storeId as store_id.");
            case "create_folder":
                return opening + "move_mail never creates folders now: make the folder with create_folder(parent_id, "
                    + "name) first, then pass its folderId to move_mail as folder_id.";
            default:
                return opening;
        }
    }
}
