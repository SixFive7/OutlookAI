// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Where the number of mails in a mailbox comes from: from one table of each mailbox, all tables asked for at once, and
/// from Outlook folder by folder where there is no table.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class WholeMailboxCountTests
{
    [Fact]
    public void ASearchOverEverything_AsksForAllTablesAtOnce_AndOutlookForNoFolder()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.DataFile("Archive").Holding(world, "Inbox", 4);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.Before = (step, _) => Assert.False(step == "folders" && world.TablesAsked == 0, "Outlook was asked folder by folder");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com, Archive"), (world.TablesAsked, string.Join(", ", world.Counted)));
    }

    [Fact]
    public void AMailboxThatGivesNoTable_IsAskedOfOutlook_AndJudgedAsTheOthersAre()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        Folder other = world.DataFile("Archive").Holding(world, "Inbox", 4);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.GivesNoTable = m => m == other.Mailbox;
        using MailService service = world.Service();
        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com, Archive"), (world.TablesAsked, string.Join(", ", world.Counted)));

        world.Put(other, "a mail it has not taken in", Noon.AddDays(-9));
        world.Windows = Working();
        Assert.Equal(("behind", "Archive"), (Refused(service).Refusal.Reason, Refused(service).Refusal.Store));
    }

    [Fact]
    public void ATableQuestionThatFails_LeavesNothingUnjudged()
    {
        SearchWorld world = OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        world.GivesNoTable = _ => throw new InvalidOperationException("the helper ended");
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(Request())));
        Assert.Equal((1, "alice@example.com"), (world.TablesAsked, string.Join(", ", world.Counted)));
    }

    /// <summary>
    /// A table is opened by the mailbox's id alone, and the two entries of a mailbox that is listed twice have the same
    /// one. So its table counts only when it was read from the copy on this PC. Otherwise Outlook is asked, which knows
    /// the entry.
    /// </summary>
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void AMailboxOutlookListsTwice_IsCountedFromTheCopyOnThisPc(bool oneFolder, bool opensAnother)
    {
        SearchWorld world = SearchAnswerOrRefusalTests.ListedTwice(out Mailbox own, out _);
        Folder inbox = own.Holding(world, "Inbox", 3);
        world.PutIndexed(inbox, "invoice one", Noon.AddDays(-2));
        string name = own.Name;
        world.GivesNoTable = m => opensAnother && m.Name == name;
        using MailService service = world.Service();

        Assert.Equal(new[] { "invoice one" }, Subjects(service.Search(oneFolder ? Request(folderId: inbox.Id) : Request())));
        Assert.Equal(oneFolder ? new[] { (name, true) } : new[] { ("alice@example.com", false), (name, true) }, world.AskedForItsTable);
        Assert.Single(world.Counted, name);
    }

    [Fact]
    public void AMailboxOutlookListsTwice_AndKeepsNoCopyOf_IsAskedForNoTable()
    {
        ComStoreDetail[] twice = { new("Info", "AA80", 1, false), new("info@example.com", "AA80", 4, false) };
        SearchWorld world = new();
        Mailbox[] entries = twice.Select(d => world.Add(new Mailbox(d, null, d.DisplayName, null))).ToArray();
        entries[1].Holding(world, "Inbox", 4);
        using MailService service = world.Service();

        Assert.Equal(4, service.CountMails(TestFolders.WithRoots(twice)[1]));
        Assert.Equal(0, world.TablesAsked);
    }

    [Fact]
    public void TheNumberOfMailsInOneMailbox_ComesFromItsTableToo()
    {
        SearchWorld world = OneDataFile(out Folder inbox, mails: 7);
        using MailService service = world.Service();

        Assert.Equal(7, service.CountMails(TestFolders.WithRoots(new[] { inbox.Mailbox.Detail })[0]));
        Assert.Equal(1, world.TablesAsked);
    }

    /// <summary>A server that does not answer would hold up every question after this one.</summary>
    [Fact]
    public void AMailboxReadFromItsServer_IsAskedForNoTable()
    {
        SearchWorld world = OneDataFile(out _);
        Mailbox archive = world.Add(new Mailbox(new ComStoreDetail("Online Archive", "AA40", 1, false), null, "Online Archive", null));
        archive.Holding(world, "Inbox", 4);
        using MailService service = world.Service();

        Assert.Equal(4, service.CountMails(TestFolders.WithRoots(new[] { archive.Detail })[0]));
        Assert.Equal((0, "Online Archive"), (world.TablesAsked, string.Join(", ", world.Counted)));
    }

    /// <summary>Which mailboxes are asked for their table and their default folders: only those on this PC.</summary>
    [Theory]
    [InlineData(3, null, false, true)]
    [InlineData(0, true, false, true)]
    [InlineData(0, false, false, false)]
    [InlineData(0, false, true, false)]
    [InlineData(1, false, false, false)]
    [InlineData(1, false, true, true)]
    [InlineData(2, false, true, false)]
    [InlineData(null, null, true, false)]
    public void WhatOutlookHasOfAMailbox_IsOnThisPc(int? kind, bool? cached, bool inTheIndex, bool isHere)
    {
        Assert.Equal(isHere, new ComStoreDetail("A", "AA", kind, cached).IsOnThisPc(inTheIndex));
    }
}
