using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// OutlookAI Settings opens, whole: every control of every tab is made and laid out, by the add-in's own files in a .NET
/// Framework process (<c>OutlookAI.AuditLogStress</c>, mode settings-window). On 2026-12-28 one line that stood two lines too
/// early kept the window away in every Outlook, and no test saw it, because the tests on the window read its source.
/// Windows then loads its drawing style anew, as for another scale of the screen, and the window is told to paint itself again.
/// The mouse wheel then changes no list, because every list stores its choice at once; over a list, and over a box
/// with nothing to scroll, it scrolls the page. What is typed is kept when Outlook closes the window. Settings that an
/// earlier OutlookAI locked have a button that unlocks them, and without one it is not there.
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
        string[] lines = await Open(rows, leftOut.ToString());

        Assert.Equal("unlock button: hidden", lines[1]);
        Assert.DoesNotContain(lines, l => l.StartsWith("message: ", StringComparison.Ordinal));
    }

    /// <summary>The lists that <see cref="Open"/> turns the wheel over afterwards are the unlocked ones.</summary>
    [Fact]
    public async Task WhatAnEarlierOutlookAILocked_IsUnlockedWithItsButton_AfterAYes()
    {
        string[] lines = await Open("hidden, room for them no", "0", "locked");

        string[] said = lines.Skip(1).TakeWhile(l => !l.StartsWith("tab: ", StringComparison.Ordinal)).ToArray();
        Assert.Collection(said,
            l => Assert.Equal("unlock button: shown", l),
            l => Assert.Equal("unlock button: the Tab key reaches it, its text fits", l),
            l => Assert.StartsWith("message: An earlier OutlookAI locked these settings, here and in Outlook: |  | Offline period for new accounts | ", l, StringComparison.Ordinal),
            l => Assert.Equal("after no: the button is shown, 0 of the settings can be changed, the line on a restart is hidden", l),
            l => Assert.StartsWith("message: An earlier OutlookAI locked", l, StringComparison.Ordinal),
            l => Assert.StartsWith("message: Windows lets only an administrator unlock \"Offline period for new accounts\"", l, StringComparison.Ordinal),
            l => Assert.Equal("after yes, and Windows refuses: the button is shown, 0 of the settings can be changed, the line on a restart is hidden", l),
            l => Assert.StartsWith("message: An earlier OutlookAI locked", l, StringComparison.Ordinal),
            l => Assert.Equal("message: These settings are unlocked. Restart Outlook, so that it goes by them too.", l),
            l => Assert.Equal("after yes: the button is hidden, 4 of the settings can be changed, the line on a restart is shown", l));
    }

    /// <summary>What the live test on the Exchange machine asks of it, on the settings of the person who runs it: nowhere else.</summary>
    [Theory]
    [InlineData("lock")]
    [InlineData("unlock")]
    public async Task ThePersonsOwnSettings_AreLockedAndUnlockedOnTheExchangeMachineAlone(string what)
    {
        (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(2), "settings-window", what);

        Assert.StartsWith("refused: ", said, StringComparison.Ordinal);
        Assert.Equal(2, exitCode);
    }

    private async Task<string[]> Open(string rows, params string[] with)
    {
        (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(2), ["settings-window", .. with]);
        _output.WriteLine(said);
        Assert.True(exitCode == 0, said);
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
        return lines;
    }
}
