// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using System.Text.Json;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The button "Add to a specific project..." of OutlookAI Settings, from the folder to the file on the disk. It is somebody's
/// own file, which is often in source control and holds other servers. What text comes out is <see cref="McpConfigEditorTests"/>'.
/// </summary>
public sealed class McpProjectConfigTests : IDisposable
{
    private const string Server = @"D:\OutlookAI\McpServer\OutlookAI.McpServer.exe";

    /// <summary>Another server, with a name and a path that have an accent.</summary>
    private const string Others = """
        {
          "mcpServers": {
            "caf\u00e9": { "command": "C:\\Programme\\Caf\u00e9\\server.exe" }
          },
          "mine": [ 1,2 ]
        }
        """;

    private static readonly string OthersText = Others.Replace("\\u00e9", "\u00e9", StringComparison.Ordinal);

    private readonly string _folder = Path.Combine(Path.GetTempPath(), "OutlookAI-McpProjectConfigTests-" + Guid.NewGuid().ToString("N"));

    public McpProjectConfigTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => ScratchFiles.TryDeleteTree(_folder);

    private string Config => Path.Combine(_folder, ".mcp.json");

    private void Add()
    {
        Assert.True(McpProjectConfig.TryAddServer(_folder, Server, out string path, out string error), error);
        Assert.Equal(Config, path);
        // No file of the swap stays in somebody's project.
        Assert.Equal(new[] { Config }, Directory.GetFiles(_folder));
    }

    private static string? CommandIn(byte[] file)
    {
        using JsonDocument document = JsonDocument.Parse(file);
        return document.RootElement.GetProperty("mcpServers").GetProperty("outlookai").GetProperty("command").GetString();
    }

    [Fact]
    public void WithoutAFileOneIsMadeWithTheServerInIt()
    {
        Add();

        byte[] file = File.ReadAllBytes(Config);
        Assert.Equal((byte)'{', file[0]);
        Assert.Equal(Server, CommandIn(file));
    }

    /// <summary>Somebody's file begins with the mark of UTF-8 or does not, and keeps it as it keeps everything else.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TheServerComesBesideWhatIsThere_AndEveryOtherByteStays(bool withMark)
    {
        var encoding = new UTF8Encoding(withMark);
        File.WriteAllText(Config, OthersText, encoding);
        byte[] before = File.ReadAllBytes(Config);

        Add();

        byte[] after = File.ReadAllBytes(Config);
        int mark = withMark ? 3 : 0;
        Assert.Equal(before[..mark], after[..mark]);
        Assert.Equal(Server, CommandIn(after[mark..]));
        string text = new UTF8Encoding(false).GetString(after[mark..]);
        Assert.Contains(OthersText[OthersText.IndexOf("\"caf", StringComparison.Ordinal)..OthersText.IndexOf(" }", StringComparison.Ordinal)], text, StringComparison.Ordinal);
        Assert.Contains("\"mine\": [ 1,2 ]", text, StringComparison.Ordinal);

        // A second time nothing is written, so source control shows no change.
        DateTime written = new(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        File.SetLastWriteTimeUtc(Config, written);
        Add();
        Assert.Equal(after, File.ReadAllBytes(Config));
        Assert.Equal(written, File.GetLastWriteTimeUtc(Config));
    }

    /// <summary>
    /// Each byte that is no UTF-8 would come back as another character, in the path of another server, which then does not start.
    /// </summary>
    [Fact]
    public void AFileThatIsNotUtf8IsRefused_AndStaysAsItIs()
    {
        byte[] before = Encoding.Latin1.GetBytes(OthersText);
        File.WriteAllBytes(Config, before);

        Assert.False(McpProjectConfig.TryAddServer(_folder, Server, out _, out string error));

        Assert.Equal("OutlookAI did not change the existing .mcp.json: it is not written in UTF-8. Save it in UTF-8 first.", error);
        Assert.Equal(before, File.ReadAllBytes(Config));
    }

    [Theory]
    [InlineData("")]
    [InlineData("  \r\n")]
    [InlineData("{ \"mcpServers\": ")]
    public void AFileThatDoesNotParseOrIsEmptyIsRefused_AndStaysAsItIs(string text)
    {
        File.WriteAllText(Config, text);

        Assert.False(McpProjectConfig.TryAddServer(_folder, Server, out _, out string error));

        Assert.StartsWith("OutlookAI did not change the existing .mcp.json: ", error, StringComparison.Ordinal);
        Assert.EndsWith(".", error, StringComparison.Ordinal);
        Assert.Equal(text, File.ReadAllText(Config));
    }

    [Fact]
    public void AFileThatCannotBeWrittenIsSaid_AndNothingIsLeftBesideIt()
    {
        File.WriteAllText(Config, OthersText);
        using var held = new FileStream(Config, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);

        Assert.False(McpProjectConfig.TryAddServer(_folder, Server, out _, out string error));

        Assert.StartsWith("Could not write " + Config + ": ", error, StringComparison.Ordinal);
        Assert.Equal(new[] { Config }, Directory.GetFiles(_folder));
    }

    [Fact]
    public void AFolderThatIsGoneIsSaid()
    {
        Assert.False(McpProjectConfig.TryAddServer(Path.Combine(_folder, "gone"), Server, out _, out string error));
        Assert.Equal("That folder no longer exists.", error);
    }
}
