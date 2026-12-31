// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A message as Claude Code is given it on its stdin: what a stand-in for it wrote down, read back.</summary>
/// <param name="Blocks">What it is made of, in order.</param>
internal sealed record SentMessage(IReadOnlyList<SentBlock> Blocks)
{
    /// <summary>Everything in it that is words.</summary>
    public string Words { get; } = string.Join("\n", Blocks.Where(b => b.Words != null).Select(b => b.Words));

    /// <summary>The pictures and PDFs in it.</summary>
    public IReadOnlyList<SentBlock> Files { get; } = Blocks.Where(b => b.Words == null).ToList();

    /// <summary>Reads the one line of JSON that a message is.</summary>
    public static SentMessage Of(string line)
    {
        using JsonDocument message = JsonDocument.Parse(line);
        return new SentMessage(message.RootElement.GetProperty("message").GetProperty("content").EnumerateArray()
            .Select(block => block.TryGetProperty("text", out JsonElement text)
                ? new SentBlock(text.GetString(), "text", Array.Empty<byte>())
                : new SentBlock(null, block.GetProperty("source").GetProperty("media_type").GetString()!, block.GetProperty("source").GetProperty("data").GetBytesFromBase64()))
            .ToList());
    }
}

/// <summary>One part of a message.</summary>
/// <param name="Words">The words; null for a picture or a PDF.</param>
/// <param name="MediaType">What the bytes are: "image/png".</param>
/// <param name="Bytes">The file, byte for byte; empty for words.</param>
internal sealed record SentBlock(string? Words, string MediaType, byte[] Bytes);
