using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Outbox and Drafts as a search reads them (question 260): whole, and from their table alone.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class WaitingMailTests
{
    private const string Store = "alice@example.com";
    private static readonly DateTime Noon = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Utc);
    private static readonly string Outbox = TestFolders.FolderEntryId(Store, "Outbox");

    /// <summary>
    /// A page as Outlook's table gives it, in the order the columns are asked for: id, subject, class, size, last change,
    /// sender's name and address, To, Cc, Bcc, attachments, and the beginning of the text.
    /// </summary>
    private static List<ComMailBrief?> Page(bool withText, params object?[][] rows) => PageOf(OutlookComSession.WholeSweptFolderKind, withText, rows);

    private static List<ComMailBrief?> PageOf(string kind, bool withText, params object?[][] rows)
    {
        // Outlook's arrays do not have to start at 0.
        Array page = Array.CreateInstance(typeof(object), new[] { rows.Length, rows[0].Length }, new[] { 1, 1 });
        for (int r = 0; r < rows.Length; r++)
        {
            for (int c = 0; c < rows[r].Length; c++)
            {
                page.SetValue(rows[r][c], r + 1, c + 1);
            }
        }

        return OutlookComSession.WaitingMailOf(page, withText, kind, Store, "AA10", "Outbox", Outbox, "Outbox");
    }

    private static object?[] Waiting(string? id, string? text = "See you tomorrow.", object? attachments = null) => new[]
    {
        id, "Offer", "IPM.Note", 1234, Noon, "Alice", Store, "Bob; carol@example.com", "", "dave@example.com", attachments ?? false, text,
    };

    [Fact]
    public void AMailInTheOutbox_IsReadFromItsRow()
    {
        ComMailBrief mail = Assert.Single(Page(true, Waiting("AB01")))!;
        Assert.Equal(
            ("AB01", "Offer", "Alice", Store, "Outbox", "Outbox", 1234L),
            (mail.EntryId, mail.Subject, mail.SenderName, mail.SenderAddress, mail.FolderPath, mail.FolderName, mail.SizeBytes));
        Assert.Equal((OutlookComSession.WholeSweptFolderKind, Outbox, "AA10"), (mail.FolderKind, mail.FolderEntryId, mail.StoreId));
        Assert.Equal(Noon.ToLocalTime(), mail.ReceivedTime);
        Assert.Equal((false, null), (mail.HasAttachments, mail.BodyTruncated));

        // Everyone it goes to can be searched for: names as they stand, and addresses where the name is one.
        static bool To(ComMailBrief mail, string who) => FreshMerge.MatchesRecipient(mail, SearchWords.Parse(who, "to"));
        Assert.True(To(mail, "Bob"));
        Assert.True(To(mail, "carol@example.com"));
        Assert.True(To(mail, "dave@example.com"));
        Assert.False(To(mail, "erin@example.com"));
        Assert.True(FreshMerge.MatchesWords(mail, SearchWords.Parse("tomorrow", "query"), SearchIn.Everywhere));
    }

    [Fact]
    public void WhatARowDoesNotHoldWhole_CountsAsCut()
    {
        string cut = new('x', OutlookComSession.TableTextLimit);
        List<ComMailBrief?> mails = Page(true, Waiting("AB01", cut), Waiting("AB02", attachments: true), Waiting("AB03", null), Waiting(null), Waiting("AB04", cut[1..]));
        Assert.Equal(new bool?[] { true, true, true, null }, mails.OfType<ComMailBrief>().Select(m => m.BodyTruncated));

        // A row without an id cannot be a mail to find, and is counted as one that was not read.
        Assert.Null(mails[3]);

        // An Outlook that does not give the text: every mail's text is unknown.
        Assert.True(Assert.Single(Page(false, Waiting("AB05")))!.BodyTruncated);
    }

    [Fact]
    public void AFolderReadWhole_CountsByWhatWasRead_AnEmptyOneToo_AndNotOneThatWasNotReadToItsEnd()
    {
        foreach (string kind in new[] { OutlookComSession.WholeSweptFolderKind, OutlookComSession.DraftsFolderKind })
        {
            // The limit of new mail per folder, 2 here, is not this folder's: it has one of its own.
            List<ComMailBrief> waiting = PageOf(kind, true, Waiting("AB01"), Waiting("AB02"), Waiting("AB03")).Select(m => m!).ToList();
            NewMailRead Read(IReadOnlyList<ComMailBrief> mails, params string[] whole) =>
                NewMailRead.Of(new ComSweepResult(mails, 1, 0, foldersReadWhole: whole), _ => Noon.AddDays(5), 2, time => time);
            NewMailRead read = Read(waiting, Outbox);
            Assert.Equal(3, read.CountReadWhole(Outbox));
            Assert.Null(read.CountReadWhole(TestFolders.FolderEntryId(Store, "Inbox")));
            Assert.True(read.HasRead("ab02"));
            Assert.Equal(0, Read(Array.Empty<ComMailBrief>(), Outbox).CountReadWhole(Outbox));

            // It stopped at its limit or at a row without an id, so there can be more: the folder goes by the index then.
            Assert.Null(Read(waiting).CountReadWhole(Outbox));
        }
    }
}
