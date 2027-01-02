// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The threads that ask mailboxes something through MAPI. What a real mailbox answers is for the live tests.
/// </summary>
public sealed class MapiQuestionTests
{
    private const int Patiently = 30_000;

    [Fact]
    public void OneQuestionIsAnsweredAfterTheOther_OnOneThread()
    {
        WaitingLine line = new("test");
        List<(int Question, int Thread)> asked = new();

        for (int i = 1; i <= 3; i++)
        {
            Assert.Null(line.Ask(Patiently, _ => asked.Add((i, Environment.CurrentManagedThreadId))));
        }

        Assert.Equal(new[] { 1, 2, 3 }, asked.Select(a => a.Question));
        int thread = Assert.Single(asked.Select(a => a.Thread).Distinct());
        Assert.NotEqual(Environment.CurrentManagedThreadId, thread);
    }

    /// <summary>The line lives as long as its mailbox does, and the answers to one search can be all its folders.</summary>
    [Fact]
    public void WhatAQuestionWorkedWith_IsLetGoOf_WhenItIsAnswered()
    {
        WaitingLine line = new("test");

        WeakReference answers = Ask(line);

        Assert.True(
            SpinWait.SpinUntil(
                () =>
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    return !answers.IsAlive;
                },
                Patiently),
            "the line still holds what the last question worked with");
        GC.KeepAlive(line);

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static WeakReference Ask(WaitingLine line)
        {
            List<int> held = new();
            Assert.Null(line.Ask(Patiently, _ => held.Add(1)));
            return new WeakReference(held);
        }
    }

    [Fact]
    public void AQuestionAskedWhileAnotherIsAnswered_IsAnsweredAfterIt()
    {
        WaitingLine line = new("test");
        using ManualResetEventSlim begun = new();
        using ManualResetEventSlim goOn = new();
        bool firstIsDone = false;
        Func<string?> first = line.Begin(Patiently, _ =>
        {
            begun.Set();
            goOn.Wait();
            firstIsDone = true;
        });
        Assert.True(begun.Wait(Patiently), "the first question was not taken up");
        bool answeredAfterIt = false;
        Func<string?> second = line.Begin(Patiently, _ => answeredAfterIt = firstIsDone);

        goOn.Set();

        Assert.Null(first());
        Assert.Null(second());
        Assert.True(answeredAfterIt);
    }

    [Fact]
    public void BehindAQuestionThatHangs_NobodyWaits_AndItIsToldThatItsCallerIsGone()
    {
        WaitingLine line = new("test");
        using ManualResetEventSlim goOn = new();
        using ManualResetEventSlim ended = new();
        bool toldSo = false;

        string? hung = line.Ask(100, isGivenUp =>
        {
            goOn.Wait();
            toldSo = isGivenUp();
            ended.Set();
        });
        bool answered = false;
        string? next = line.Ask(Patiently, _ => answered = true);

        Assert.Equal("no answer in 0.1 seconds", hung);
        Assert.Equal("an earlier question has had no answer yet", next);
        Assert.False(answered);

        goOn.Set();
        Assert.True(ended.Wait(Patiently));
        Assert.True(toldSo);
        Assert.True(SpinWait.SpinUntil(() => line.Ask(Patiently, _ => answered = true) == null, Patiently), "the line never went on");
        Assert.True(answered);
    }

    [Fact]
    public void OneThatDoesNotAnswer_CostsNoOtherItsAnswer_NowOrLater()
    {
        WaitingLines lines = new("test");
        string[] mailboxes = { "a", "hangs", "b" };
        using ManualResetEventSlim goOn = new();
        void Work(int which, Func<bool> isGivenUp)
        {
            if (mailboxes[which] == "hangs")
            {
                goOn.Wait();
            }
        }

        Assert.Equal(new[] { null, "no answer in 2 seconds", null }, lines.AskEach(2_000, mailboxes, Work));
        Assert.Equal(new[] { null, "an earlier question has had no answer yet", null }, lines.AskEach(Patiently, mailboxes, Work));
        goOn.Set();
    }

    /// <summary>What a thread keeps for the next question it lets go of by itself, once, when none comes for a while.</summary>
    [Fact]
    public void AfterAWhileWithoutWork_TheThreadDoesWhatItDoesWhenIdle_Once()
    {
        using ManualResetEventSlim idle = new();
        int times = 0;
        int idleOn = 0;
        WaitingLine line = new("test", idleMs: 200, () =>
        {
            Interlocked.Increment(ref times);
            idleOn = Environment.CurrentManagedThreadId;
            idle.Set();
        });
        int askedOn = 0;

        Assert.Null(line.Ask(Patiently, _ => askedOn = Environment.CurrentManagedThreadId));
        Assert.True(idle.Wait(Patiently), "the thread never did it");
        Thread.Sleep(600);
        Assert.Equal((1, askedOn), (Volatile.Read(ref times), idleOn));

        idle.Reset();
        Assert.Null(line.Ask(Patiently, _ => { }));
        Assert.True(idle.Wait(Patiently), "it did it only the first time");
    }

    [Fact]
    public void AllThatWereAsked_AreTold_EachOnItsOwnThread()
    {
        WaitingLines lines = new("test");
        System.Collections.Concurrent.ConcurrentDictionary<int, string> threads = new();
        string[] mailboxes = { "a", "b" };
        lines.AskAll(Patiently, () => Assert.Fail("nobody was asked anything"));
        Assert.All(lines.AskEach(Patiently, mailboxes, (which, _) => threads[Environment.CurrentManagedThreadId] = mailboxes[which]), Assert.Null);

        System.Collections.Concurrent.ConcurrentBag<string> told = new();
        lines.AskAll(Patiently, () => told.Add(threads[Environment.CurrentManagedThreadId]));

        Assert.Equal(mailboxes, told.Order());
    }

    /// <summary>
    /// A mailbox that Outlook closed is not asked any more, and its data file has to come free though others still are.
    /// </summary>
    [Fact]
    public void AMailboxNobodyAsksAnyMore_IsLetGoOf_WhileAnotherIsAskedOn()
    {
        long now = 0;
        List<string> opened = new();
        List<string> letGo = new();
        KeptOpen<string> kept = new(keptForMs: 10, letGo.Add, () => now);
        void Ask(params string[] mailboxes)
        {
            foreach (string mailbox in mailboxes)
            {
                Assert.Equal(mailbox, kept.Get(mailbox, () =>
                {
                    opened.Add(mailbox);
                    return mailbox;
                }));
            }

            kept.LetGoOfUnasked();
        }

        Ask("a", "b");
        now = 10;
        Ask("a");
        Assert.Empty(letGo);
        now = 11;
        Ask("a");
        Assert.Equal(new[] { "b" }, letGo);
        Assert.Equal(new[] { "a", "b" }, opened);

        Ask("b");
        Assert.Equal(new[] { "a", "b", "b" }, opened);
        kept.LetGo();
        Assert.Equal(new[] { "a", "b", "b" }, letGo.Order());
    }

    /// <summary>
    /// Outlook's copy of a shared mailbox is refused to a program that asks to read alone, and opens with all the
    /// access the account has (measured). One that the profile lists twice stays refused: its id could then open its
    /// other entry.
    /// </summary>
    [Theory]
    [InlineData(false, false, false, 0x81u)]
    [InlineData(false, true, false, 0x81u)]
    [InlineData(true, false, false, 0x91u)]
    [InlineData(true, true, false, 0x81u)]
    [InlineData(true, false, true, 0x181u)]
    [InlineData(false, false, true, 0x181u)]
    public void OnlyASharedMailboxOnThisPc_IsOpenedWithAllAccess(bool isShared, bool onlyTheCopyHere, bool onTheServer, uint how)
    {
        Assert.Equal(how, MapiQuestions.HowToOpen(new ComMailboxToCount("0A", "0B", onlyTheCopyHere, isShared), onTheServer));
    }

    /// <summary>
    /// A shared mailbox takes seconds to answer, so two are asked side by side, and one that fails takes no other's
    /// session with it.
    /// </summary>
    [Fact]
    public void TheUsersOwnMailboxesAreAskedByOneThread_AndEachSharedOneByItsOwn()
    {
        ComMailboxToCount own = new("0A", "01"), alsoOwn = new("0B", "02"), shared = new("0C", "03", isShared: true), alsoShared = new("0D", "04", isShared: true);

        Assert.Equal(MapiQuestions.LineOf(own, onTheServer: false), MapiQuestions.LineOf(alsoOwn, onTheServer: false));
        string[] lines =
        {
            MapiQuestions.LineOf(own, onTheServer: false), MapiQuestions.LineOf(shared, onTheServer: false), MapiQuestions.LineOf(alsoShared, onTheServer: false),
            MapiQuestions.LineOf(own, onTheServer: true), MapiQuestions.LineOf(alsoOwn, onTheServer: true), MapiQuestions.LineOf(shared, onTheServer: true),
        };
        Assert.Equal(lines.Length, lines.Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    /// <summary>No MAPI session is begun for it either: the test's own PC has no profile of that name.</summary>
    [Fact]
    public void AMailboxWithoutAnId_OrWithoutThatOfItsTopFolder_IsNotOpened()
    {
        IReadOnlyList<string> said = MapiQuestions.Ask(
            "no such profile", new[] { new ComMailboxToCount("0A0B", null), new ComMailboxToCount("0A0B", string.Empty), new ComMailboxToCount(string.Empty, "0C") },
            onTheServer: false, Patiently, (_, _, _, _) => "opened", because => because);

        Assert.Equal(
            new[] { "Outlook gave no id of the mailbox's top folder", "Outlook gave no id of the mailbox's top folder", "Outlook gave no id to open the mailbox by" }, said);
    }

    [Fact]
    public void WhatWentWrong_IsTheAnswer_AndTheNextQuestionIsAsked()
    {
        WaitingLine line = new("test");

        Assert.Equal("it broke", line.Ask(Patiently, _ => throw new InvalidOperationException("it broke")));
        Assert.Null(line.Ask(Patiently, _ => { }));
    }

    [Theory]
    [InlineData(SpecialFolders.ValidFolderMaskSchema, 0x35DF0003)]
    [InlineData(SpecialFolders.DraftsEntryIdSchema, 0x36D70102)]
    [InlineData(SpecialFolders.AdditionalRenEntryIdsSchema, 0x36D81102)]
    [InlineData(SpecialFolders.ParentEntryIdSchema, 0x0E090102)]
    public void APropertyOutlookNamesByItsTag_IsAskedOfMapiByThatTag(string schemaName, uint tag)
    {
        Assert.Equal(tag, MapiSpecialFolderStore.TagOf(schemaName));
    }

    [Fact]
    public void APropertyWithAnotherKindOfName_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => MapiSpecialFolderStore.TagOf("urn:schemas:httpmail:subject"));
    }
}
