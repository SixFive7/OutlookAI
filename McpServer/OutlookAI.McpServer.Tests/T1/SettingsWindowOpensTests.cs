// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// OutlookAI Settings opens, whole: every control of every tab is made and laid out, by the add-in's own files in a .NET
/// Framework process (<c>OutlookAI.AuditLogStress</c>, mode settings-window). One line in the wrong place can keep the window
/// away in every Outlook, and a test that reads the source does not see that.
/// <para>
/// Then, in the open window: Windows loads its drawing style anew, as for another scale of the screen, and the window is told to
/// paint itself again. The mouse wheel changes no list, because every list stores its choice at once; over a list, and over a
/// box with nothing to scroll, it scrolls the page. What is typed is kept when Outlook closes the window. Settings that an
/// earlier OutlookAI locked unlock at the add-in's start, and while they do not, the window says why.
/// </para>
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

        Assert.Equal("4 of the settings can be changed, the line on a restart is hidden, what is locked: nothing", lines[1]);
    }

    /// <summary>
    /// The add-in's own step, at two starts of Outlook: at the first Windows refuses, and at the second it does not. The window
    /// opens after each, and the lists that <see cref="Open"/> turns the wheel over are the unlocked ones.
    /// </summary>
    [Fact]
    public async Task WhatAnEarlierOutlookAILocked_UnlocksAtAStart_AndTheWindowSaysWhyWhileItDoesNot()
    {
        string[] lines = await Open("hidden, room for them no", "0", "locked");

        Assert.StartsWith("0 of the settings can be changed, the line on a restart is hidden, what is locked: The settings marked \"Set by an earlier OutlookAI\" are locked, "
            + "here and in Outlook. Windows lets only an administrator unlock them. ", lines[0], StringComparison.Ordinal);
        Assert.Equal("4 of the settings can be changed, the line on a restart is shown, what is locked: nothing", lines[2]);
    }

    /// <summary>The mode that locks the settings of the person who runs it is for the live test on the Exchange machine, and refuses everywhere else.</summary>
    [Fact]
    public async Task ThePersonsOwnSettings_AreLockedOnTheExchangeMachineAlone()
    {
        (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(2), "settings-window", "lock");

        Assert.StartsWith("refused: ", said, StringComparison.Ordinal);
        Assert.Equal(2, exitCode);
    }

    private async Task<string[]> Open(string rows, params string[] with)
    {
        (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(2), ["settings-window", .. with]);
        _output.WriteLine(said);
        Assert.True(exitCode == 0, said);
        string[] lines = said.Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal("opened: rows of mailboxes left out " + rows, lines.Single(l => l.StartsWith("opened: ", StringComparison.Ordinal)));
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
