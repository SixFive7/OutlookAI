// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.Json.Serialization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Protocol
{
    /// <summary>
    /// How a <see cref="ComDraftBody"/> crosses the pipe. Written by hand, because the type has a private constructor and
    /// only factories. It stands here and not in Core: Core is also built for net48, where System.Text.Json is not there.
    /// </summary>
    internal sealed class ComDraftBodyConverter : JsonConverter<ComDraftBody>
    {
        public override ComDraftBody? Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            if (reader.TokenType == JsonTokenType.Null)
            {
                return null;
            }

            bool isHtml = false;
            string text = string.Empty;
            string html = string.Empty;
            bool leavesText = false;
            IReadOnlyList<string>? remove = null;
            IReadOnlyList<string> ownTables = Array.Empty<string>();

            if (reader.TokenType != JsonTokenType.StartObject)
            {
                throw new JsonException("Expected an object for ComDraftBody.");
            }

            while (reader.Read())
            {
                if (reader.TokenType == JsonTokenType.EndObject)
                {
                    break;
                }

                if (reader.TokenType != JsonTokenType.PropertyName)
                {
                    continue;
                }

                string? name = reader.GetString();
                if (!reader.Read())
                {
                    break;
                }

                switch (name)
                {
                    case "isHtml":
                    case "IsHtml":
                        isHtml = reader.TokenType == JsonTokenType.True;
                        break;
                    case "text":
                    case "Text":
                        text = reader.GetString() ?? string.Empty;
                        break;
                    case "html":
                    case "Html":
                        html = reader.GetString() ?? string.Empty;
                        break;
                    case "leavesText":
                        leavesText = reader.TokenType == JsonTokenType.True;
                        break;
                    case "remove":
                        remove = JsonSerializer.Deserialize<string[]>(ref reader, options) ?? Array.Empty<string>();
                        break;
                    case "ownTables":
                        ownTables = JsonSerializer.Deserialize<string[]>(ref reader, options) ?? Array.Empty<string>();
                        break;
                    default:
                        reader.Skip();
                        break;
                }
            }

            // Through the factories, so that the type itself sees to it that exactly one of the two is filled.
            ComDraftBody body = isHtml ? ComDraftBody.FromHtml(html) : ComDraftBody.FromText(text);
            if (remove == null)
            {
                return body;
            }

            DraftWriteOptions write = new(remove, ownTables);
            return leavesText ? ComDraftBody.NoText(write) : body.With(write);
        }

        public override void Write(Utf8JsonWriter writer, ComDraftBody value, JsonSerializerOptions options)
        {
            writer.WriteStartObject();
            writer.WriteBoolean("isHtml", value.IsHtml);
            writer.WriteString("text", value.Text);
            writer.WriteString("html", value.Html);
            writer.WriteBoolean("leavesText", value.LeavesText);
            if (!ReferenceEquals(value.Options, DraftWriteOptions.KeepEverything))
            {
                // Left out for a body that has none: the other side then has none either, not an empty set of them.
                writer.WritePropertyName("remove");
                JsonSerializer.Serialize(writer, value.Options.Remove, options);
                writer.WritePropertyName("ownTables");
                JsonSerializer.Serialize(writer, value.Options.OwnTables, options);
            }

            writer.WriteEndObject();
        }
    }
}
