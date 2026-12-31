// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A string as JSON writes it: the counterpart of the reader <see cref="JsonTree"/>. Pure.</summary>
    public static class JsonText
    {
        /// <summary>The string without the quotes around it.</summary>
        public static string Escape(string? text)
        {
            using (var writer = new StringWriter(CultureInfo.InvariantCulture))
            {
                WriteEscaped(writer, text);
                return writer.ToString();
            }
        }

        /// <summary>Writes the string with the quotes around it.</summary>
        public static void Write(TextWriter writer, string? text)
        {
            writer.Write('"');
            WriteEscaped(writer, text);
            writer.Write('"');
        }

        private static void WriteEscaped(TextWriter writer, string? text)
        {
            foreach (char c in text ?? "")
            {
                switch (c)
                {
                    case '"': writer.Write("\\\""); break;
                    case '\\': writer.Write("\\\\"); break;
                    case '\b': writer.Write("\\b"); break;
                    case '\f': writer.Write("\\f"); break;
                    case '\n': writer.Write("\\n"); break;
                    case '\r': writer.Write("\\r"); break;
                    case '\t': writer.Write("\\t"); break;
                    default:
                        if (c < ' ')
                            writer.Write("\\u" + Hex.Lower(c, 4));
                        else
                            writer.Write(c);
                        break;
                }
            }
        }
    }
}
