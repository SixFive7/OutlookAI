using OutlookAI.Core.SearchCheck;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What the live tests of the repairs of a search (<see cref="LiveSearchRepairTests"/>) rest on, without a guest.</summary>
public sealed class SearchRepairHarnessTests
{
    [Theory]
    [InlineData("NOT SERVED: the run was not given -SearchServiceRequests")]
    [InlineData("NO ANSWER in 300 s")]
    [InlineData("FAILED: Service 'Windows Search (WSearch)' cannot be stopped.")]
    [InlineData("unknown request 'halt'")]
    public void AGuestThatDidNotDoIt_IsTheReason_AndNeverTheRepair(string answer)
    {
        string wrong = SearchGuest.WhyNotDone("stop", answer)!;
        Assert.Contains(answer, wrong, StringComparison.Ordinal);
        Assert.EndsWith("this says nothing about the repair", wrong, StringComparison.Ordinal);
        Assert.Null(SearchGuest.WhyNotDone("stop", "stopped"));
        Assert.Null(SearchGuest.WhyNotDone("hang-off", "12:00:01.2 froze SearchProtocolHost 4242; 4242 was ended after 178.9 s frozen"));
    }

    /// <summary>The words those answers begin with are written in two other files, and a new wording there would let a failure pass for a deed.</summary>
    [Fact]
    public void TheWordsOfAnAnswerThatSaysNo_AreTheOnesTheGuestUses()
    {
        string client = Read("McpServer/OutlookAI.McpServer.Tests/T2/SearchTruthStates.cs");
        string script = Read("Testbed/guest/Serve-SearchServiceRequests.ps1");
        Assert.All(SearchGuest.NotDone, words => Assert.Contains("return \"" + words, client + script.Replace("$answer = \"", "return \"", StringComparison.Ordinal), StringComparison.Ordinal));
        Assert.Contains("'hang-protocol-once' {", script, StringComparison.Ordinal);
        Assert.Contains("'hang-off' {", script, StringComparison.Ordinal);
        Assert.Contains("'stop' {", script, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("SERVICE_NAME: X TYPE : 10 WIN32_OWN_PROCESS STATE : 4 RUNNING (STOPPABLE, NOT_PAUSABLE) WIN32_EXIT_CODE : 0 (0x0)", 4)]
    [InlineData("SERVICE_NAME: X TYPE : 10 WIN32_OWN_PROCESS STATE : 1 STOPPED WIN32_EXIT_CODE : 1064 (0x428)", 1)]
    [InlineData("[SC] EnumQueryServicesStatus:OpenService FAILED 1060:", null)]
    public void TheStateOfAService_IsReadFromWhatWindowsWrites(string written, int? state)
    {
        Assert.Equal(state, DependentTestServices.State(written));
    }

    /// <summary>The script that prepares a guest and the tests that need it name the same services and files, and the runner starts it.</summary>
    [Fact]
    public void WhatTheTestsLookFor_IsWhatTheScriptMakes()
    {
        string script = Read("Testbed/guest/Set-SearchRepairTestState.ps1");
        Assert.All(
            new[] { DependentTestServices.Folder, DependentTestServices.Prepared, DependentTestServices.RefuseToStart, DependentTestServices.Follows, DependentTestServices.Refuses },
            name => Assert.Contains(name, script[script.IndexOf("#>", StringComparison.Ordinal)..], StringComparison.Ordinal));

        string runner = Read("Testbed/host/Invoke-LiveTierOnGuest.ps1");
        Assert.Contains("'Set-SearchRepairTestState.ps1'", runner, StringComparison.Ordinal);
        Assert.Contains("[switch] $SearchRepairs,", runner, StringComparison.Ordinal);
        Assert.Contains(" -SearchRepairs ", LiveSearchRepairFixture.NotRunLine, StringComparison.Ordinal);
    }

    /// <summary>Mails that are on the server alone pass every sweep unseen; the run counts as not clean only by this line.</summary>
    [Fact]
    public void MailsLeftOnTheServer_AreSaidInTheWordsTheRunnerReads()
    {
        string runner = Read("Testbed/host/Invoke-LiveTierOnGuest.ps1");
        Assert.Contains("$line.StartsWith('" + LiveOlderMailTests.NotProvenClean + "', [System.StringComparison]::Ordinal)", runner, StringComparison.Ordinal);
        Assert.Contains("[int] $RunTimeoutMinutes", runner, StringComparison.Ordinal);
    }

    [Fact]
    public void TheRepairsRunOnlyInARunThatSelectsThemAlone()
    {
        Assert.True(LiveTierRunPlan.SelectsOnly(new[] { LiveCollections.SearchRepairs }, LiveCollections.SearchRepairs));
        Assert.False(LiveTierRunPlan.SelectsOnly(new[] { LiveCollections.Phase3, LiveCollections.SearchRepairs }, LiveCollections.SearchRepairs));
        Assert.False(LiveTierRunPlan.SelectsOnly(LiveCollections.All, LiveCollections.SearchRepairs));
        Assert.False(LiveTierRunPlan.SelectsOnly(Array.Empty<string>(), LiveCollections.SearchRepairs));
        Assert.False(LiveTierRunPlan.SelectsOnly(null, LiveCollections.SearchRepairs));
    }

    [Theory]
    [InlineData("Not searchable", "ROOT", 0, 0, true)]
    [InlineData("Not searchable", "deleted", 0, 0, true)]
    [InlineData("not searchable", "ROOT", 0, 0, false)]
    [InlineData("Inbox", "ROOT", 0, 0, false)]
    [InlineData(null, "ROOT", 0, 0, false)]
    [InlineData("Not searchable", "INBOX", 0, 0, false)]
    [InlineData("Not searchable", null, 0, 0, false)]
    [InlineData("Not searchable", "ROOT", 1, 0, false)]
    [InlineData("Not searchable", "ROOT", 0, 1, false)]
    public void TheFolderOfTheRepair_IsRemovedOnlyFromItsPlace_AndOnlyWhenEmpty(string? name, string? parent, int items, int folders, bool goes)
    {
        Assert.Equal("Not searchable", NotSearchableFolder.Name);
        Assert.Equal(goes, LiveNotSearchableFolder.Refuse(name, parent, "root", "DELETED", items, folders) == null);
    }

    private static string Read(string file) => File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), file));
}
