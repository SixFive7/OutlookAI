// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The sweep of the test account's mailbox as the server holds it (<see cref="ServerCopySweep"/>), on a stand-in for that
/// mailbox: what it deletes, what it leaves, and when it refuses.
/// </summary>
public sealed class ServerCopySweepTests
{
    private const string Hub = "hub@example.invalid";
    private const string Current = "oair20261228120000";
    private const string Earlier = "oair20261118021255";
    private const string TestFolder = LiveOutlookTestMailer.TestFolderNamePrefix + "-Enc";

    [Fact]
    public void WhatARecordedRunLeft_IsDeleted_TheMailThatWaitsToBeSentAndTheFolderToo()
    {
        StandInMailbox mailbox = new();
        mailbox.Folder("Outbox", 0, new ServerItem(Id("m"), Tagged(Earlier), WaitsToBeSent: true));
        mailbox.Folder("Deleted Items", 0, Item("d", Tagged(Current)));
        mailbox.Folder(TestFolder, 1);
        mailbox.Folder(TestFolder + "-Below", 2, Item("b", Tagged(Current)));

        (string? refusal, string line) = Sweep(mailbox);

        Assert.Null(refusal);
        Assert.Equal(new[] { "item m", "item d", "item b", "folder " + TestFolder + "-Below", "folder " + TestFolder }, mailbox.Deleted);
        Assert.Equal("sweep[" + Hub + ", on the server]: taggedArtifacts=0, test folders 0; removed there: 3 item(s), 2 test folder(s)", line);
    }

    [Fact]
    public void OnlyTheTagAndARecordedMarkerTogetherAreDeleted()
    {
        StandInMailbox mailbox = new();
        mailbox.Folder(
            "Inbox",
            0,
            Item("a person's mail", "Lunch"),
            Item("no subject", null),
            Item("the marker without the tag", "Re: " + Current),
            Item("the tag in other letters", Tagged(Current).ToUpperInvariant()),
            Item("the corpus", OutlookAI.RemediationTools.CorpusPlan.SubjectTag + " " + Current),
            Item("a run nobody recorded", Tagged("oair20260101000000")));

        (string? refusal, string line) = Sweep(mailbox);

        Assert.Empty(mailbox.Deleted);
        Assert.StartsWith(ServerCopySweep.Left, refusal, StringComparison.Ordinal);
        Assert.Contains("1 tagged item(s), 1 of them of no recorded run", refusal, StringComparison.Ordinal);
        Assert.Contains("taggedArtifacts=1,", line, StringComparison.Ordinal);
    }

    [Fact]
    public void ATestFolderWithSomethingElseInIt_IsLeft_AndFailsTheRun()
    {
        StandInMailbox mailbox = new();
        mailbox.Folder(TestFolder, 0, Item("ours", Tagged(Current)), Item("a person's mail", "Lunch"));

        (string? refusal, _) = Sweep(mailbox);

        Assert.Equal(new[] { "item ours" }, mailbox.Deleted);
        Assert.Contains("1 test folder(s)", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void WhatTheServerTakesAwayByItself_IsWaitedFor_AndNotDeleted()
    {
        StandInMailbox mailbox = new() { EmptiesItselfAtRead = 3 };
        mailbox.Folder("Deleted Items", 0, Item("d", Tagged(Current)));

        (string? refusal, _) = Sweep(mailbox, waits: 10);

        Assert.Null(refusal);
        Assert.Empty(mailbox.Deleted);
        Assert.Equal(3, mailbox.Reads);
    }

    [Fact]
    public void ACleanMailbox_IsReadOnce()
    {
        StandInMailbox mailbox = new();
        mailbox.Folder("Inbox", 0, Item("a person's mail", "Lunch"));

        (string? refusal, _) = Sweep(mailbox, waits: 10);

        Assert.Null(refusal);
        Assert.Equal(1, mailbox.Reads);
    }

    [Fact]
    public void BeforeARun_AMailOfNoRecordedRunRefusesIt_AndARecordedOneDoesNot()
    {
        StandInMailbox mailbox = new();
        mailbox.Folder("Outbox", 0, Item("m", Tagged(Earlier)));

        Assert.Null(ServerCopySweep.Leftovers(mailbox.Read(), Current, new[] { Earlier }).Refusal(Hub));
        Assert.NotNull(ServerCopySweep.Leftovers(mailbox.Read(), Current, Array.Empty<string>()).Refusal(Hub));
    }

    private static (string? Refusal, string Line) Sweep(StandInMailbox mailbox, int waits = 0)
    {
        List<string> lines = new();
        string? refusal = ServerCopySweep.Run(Hub, mailbox, Current, new[] { Earlier }, () => waits-- > 0, lines.Add);
        return (refusal, Assert.Single(lines));
    }

    private static string Tagged(string marker) => LiveOutlookTestMailer.SubjectTag + " p2" + marker + " a label";

    private static ServerItem Item(string id, string? subject) => new(Id(id), subject);

    private static byte[] Id(string text) => Encoding.ASCII.GetBytes(text);

    /// <summary>A mailbox in memory that keeps what was deleted from it, in order.</summary>
    private sealed class StandInMailbox : IServerCopy
    {
        private readonly List<ServerFolder> _folders = new();

        public List<string> Deleted { get; } = new();

        public int Reads { get; private set; }

        public int EmptiesItselfAtRead { get; init; }

        public void Folder(string name, int depth, params ServerItem[] items) => _folders.Add(new ServerFolder(Id(name), name, depth, items));

        public IReadOnlyList<ServerFolder> Read()
        {
            if (++Reads == EmptiesItselfAtRead)
            {
                _folders.Clear();
            }

            return _folders.ToList();
        }

        public void DeleteItems(ServerFolder folder, IReadOnlyList<ServerItem> items)
        {
            Deleted.AddRange(items.Select(i => "item " + Encoding.ASCII.GetString(i.Id)));
            int at = _folders.FindIndex(f => f.Name == folder.Name);
            _folders[at] = _folders[at] with { Items = _folders[at].Items.Except(items).ToList() };
        }

        public void DeleteEmptyFolder(ServerFolder folder)
        {
            Assert.Empty(_folders.Single(f => f.Name == folder.Name).Items);
            Deleted.Add("folder " + folder.Name);
            _folders.RemoveAll(f => f.Name == folder.Name);
        }
    }
}
