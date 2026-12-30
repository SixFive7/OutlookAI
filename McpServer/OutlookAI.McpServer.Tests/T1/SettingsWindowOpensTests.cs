using System.Diagnostics;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// OutlookAI Settings opens, whole: every control of every tab is made and laid out, by the add-in's own files in a .NET
/// Framework process (<c>OutlookAI.AuditLogStress</c>, mode settings-window). On 2026-12-28 one line that stood two lines too
/// early kept the window away in every Outlook, and no test saw it, because the tests on the window read its source.
/// Windows then loads its drawing style anew, as for another scale of the screen, and the window is told to paint itself again.
/// The mouse wheel then changes no list, because every list stores its choice at once; over a list, and over a box
/// with nothing to scroll, it scrolls the page. What is typed is kept when Outlook closes the window.
/// </summary>
public sealed class SettingsWindowOpensTests
{
    private readonly ITestOutputHelper _output;

    public SettingsWindowOpensTests(ITestOutputHelper output)
    {
        _output = output;
    }

    /// <summary>Without a mailbox left out of searches, and with one: the list has no room of its own until it holds a row.</summary>
    [Theory]
    [InlineData(0, "hidden, room for them no")]
    [InlineData(1, "shown, 1, room for them yes")]
    public async Task EveryTabOfIt_AndNoPartFailsUnseen(int leftOut, string rows)
    {
        using Process window = StressProgram.Start(StressProgram.Net48, "settings-window", leftOut.ToString());
        Task<string> reading = window.StandardOutput.ReadToEndAsync();
        bool ended = window.WaitForExit(120_000);
        if (!ended)
        {
            window.Kill();
        }

        string said = await reading;
        _output.WriteLine(said);
        Assert.True(ended, "the window did not open and close within 120 s: " + said);
        Assert.True(window.ExitCode == 0, said);
        string[] lines = said.Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal("opened: rows of mailboxes left out " + rows, lines[0]);
        Assert.Equal(new[] { "Outlook", "Claude Code", "AI apps", "Prompts", "Buttons", "Updates" }, lines.Where(l => l.StartsWith("tab: ", StringComparison.Ordinal)).Select(l => l["tab: ".Length..]));
        Assert.Contains("the drawing style loaded anew: told to paint again", lines);
        string[] lists = lines.Where(l => l.StartsWith("list: ", StringComparison.Ordinal)).ToArray();
        Assert.Equal(new[] { "OfflinePeriod", "DownloadSharedFolders", "CacheOthersMail", "DisableSyncSliderForSharedMailbox", "Model" }, lists.Select(l => l.Split(',')[0].Replace("list: cmb", "", StringComparison.Ordinal).Replace("CachedMode", "", StringComparison.Ordinal)));
        Assert.All(lists, l => Assert.EndsWith(", the wheel left it and scrolled the page, the arrow key changed it", l, StringComparison.Ordinal));
        string[] boxes = lines.Where(l => l.StartsWith("box: ", StringComparison.Ordinal)).ToArray();
        Assert.Equal(new[] { "Preamble", "ReplyRules", "SignatureRule", "SignatureSelection" }, boxes.Select(l => l.Split(',')[0].Replace("box: txtSection", "", StringComparison.Ordinal)));
        Assert.All(boxes, l => Assert.EndsWith(", 200 lines: itself, one line: the page", l, StringComparison.Ordinal));
        Assert.Contains("typed and closed: kept", lines);
        Assert.DoesNotContain(lines, l => l.StartsWith("written to the debugger: ", StringComparison.Ordinal));
        Assert.Equal("closed: yes", lines[^1]);
    }
}
