// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Encodings.Web;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// How text stands in the JSON of a tool's answer: as typed, because an AI reads it and no web page ever holds it. A code such as
/// <c>\u202E</c> is left for what nobody could see otherwise: control characters, marks of no width or for the direction of the
/// text, and characters that have no shape. .NET's own relaxed encoder does it the other way round for the marks, and it writes
/// every emoji and every no-break space as a code.
/// </summary>
internal sealed class AnswerEncoder : JavaScriptEncoder
{
    internal static readonly AnswerEncoder Instance = new();

    /// <summary>From here on Unicode has only what nobody sees, such as tags, and private characters.</summary>
    private const int FirstWithoutShape = 0xE0000;

    /// <inheritdoc />
    public override int MaxOutputCharactersPerInputCharacter => Default.MaxOutputCharactersPerInputCharacter;

    /// <inheritdoc />
    public override bool WillEncode(int unicodeScalar)
    {
        return unicodeScalar is '"' or '\\' or >= FirstWithoutShape
            || CharUnicodeInfo.GetUnicodeCategory(unicodeScalar) is UnicodeCategory.Control or UnicodeCategory.Format or UnicodeCategory.LineSeparator
                or UnicodeCategory.ParagraphSeparator or UnicodeCategory.PrivateUse or UnicodeCategory.Surrogate or UnicodeCategory.OtherNotAssigned;
    }

    /// <inheritdoc />
    public override unsafe int FindFirstCharacterToEncode(char* text, int textLength)
    {
        ReadOnlySpan<char> all = new(text, textLength);
        for (int at = 0; at < all.Length;)
        {
            if (Rune.DecodeFromUtf16(all[at..], out Rune rune, out int length) != OperationStatus.Done || WillEncode(rune.Value))
            {
                return at;
            }

            at += length;
        }

        return -1;
    }

    /// <inheritdoc />
    public override unsafe bool TryEncodeUnicodeScalar(int unicodeScalar, char* buffer, int bufferLength, out int numberOfCharactersWritten)
    {
        // Only the relaxed one writes a quote as \" and not as a code.
        JavaScriptEncoder how = unicodeScalar == '"' ? UnsafeRelaxedJsonEscaping : Default;
        return how.TryEncodeUnicodeScalar(unicodeScalar, buffer, bufferLength, out numberOfCharactersWritten);
    }
}
