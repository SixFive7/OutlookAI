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
    /// Sender's name and address, To, Cc, Bcc, attachments, From's name and address, and then the texts Outlook gave a column
    /// for: the beginning of the text, the categories, the place and the to-do title.
    /// </summary>
    private static List<ComMailBrief?> Page(params object?[][] rows) => PageWith(OutlookComSession.WaitingMailTexts, rows);

    private static List<ComMailBrief?> PageWith(IEnumerable<string> texts, params object?[][] rows) => PageOf(OutlookComSession.WholeSweptFolderKind, texts, rows);

    private static List<ComMailBrief?> PageOf(string kind, IEnumerable<string> texts, params object?[][] rows)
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

        return OutlookComSession.WaitingMailOf(page, texts.ToList(), kind, Store, "AA10", "Outbox", Outbox, "Outbox");
    }

    private static object?[] Waiting(
        string? id, string? text = "See you tomorrow.", object? attachments = null, string subject = "Offer", object? to = null, object? from = null,
        object? categories = null) => new[]
    {
        id, subject, "IPM.Note", 1234, Noon, "Alice", Store, to ?? "Bob; carol@example.com", "", "dave@example.com", attachments ?? false,
        from ?? "Alice", Store, text, categories, null, null,
    };

    private static (bool Recipients, bool Attachments, bool Others) Whole(ComMailBrief? mail) =>
        (mail!.SearchFields!.RecipientsComplete, mail.SearchFields.AttachmentsComplete, mail.SearchFields.OthersComplete);

    private static bool MayMatch(ComMailBrief? mail, string? query = null, string? from = null, string? to = null) => FreshMerge.MayMatch(
        mail!, SearchWords.Parse(query, "query"), SearchIn.Everywhere, SearchWords.Parse(from, "from"), SearchWords.Parse(to, "to"));

    [Fact]
    public void AMailInTheOutbox_IsReadFromItsRow()
    {
        ComMailBrief mail = Assert.Single(Page(Waiting("AB01", from: "Office Desk", categories: new[] { "Travel", "Later" })))!;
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

        // And whoever it is sent for, and what the user filed it under.
        Assert.True(FreshMerge.MatchesSender(mail, SearchWords.Parse("desk", "from")));
        Assert.True(FreshMerge.MatchesWords(mail, SearchWords.Parse("travel later", "query"), SearchIn.Everywhere));
        Assert.Equal((true, true, true), Whole(mail));
    }

    [Fact]
    public void WhatARowDoesNotHoldWhole_CountsAsCut()
    {
        string cut = new('x', OutlookComSession.TableTextLimit);
        List<ComMailBrief?> mails = Page(Waiting("AB01", cut), Waiting("AB03", null), Waiting(null), Waiting("AB04", cut[1..]));
        Assert.Equal(new bool?[] { true, true, null }, mails.OfType<ComMailBrief>().Select(m => m.BodyTruncated));

        // A row without an id cannot be a mail to find, and is counted as one that was not read.
        Assert.Null(mails[2]);

        // An Outlook that does not give the text: every mail's text is unknown. Nor the categories: they are.
        string[] noText = OutlookComSession.WaitingMailTexts.Skip(1).ToArray(), noCategories = OutlookComSession.WaitingMailTexts.Where((_, i) => i != 1).ToArray();
        object?[] row = Waiting("AB05");
        Assert.True(Assert.Single(PageWith(noText, row.Where((_, i) => i != 13).ToArray()))!.BodyTruncated);
        Assert.Equal((true, true, false), Whole(Assert.Single(PageWith(noCategories, row.Where((_, i) => i != 14).ToArray()))));

        // Each of these was cut, or is not in the table: a long subject, a long list of names, the names of attachments.
        Assert.Equal((true, true, false), Whole(Assert.Single(Page(Waiting("AB06", subject: cut)))));
        Assert.Equal((false, true, true), Whole(Assert.Single(Page(Waiting("AB07", to: cut)))));
        Assert.Equal((true, false, true), Whole(Assert.Single(Page(Waiting("AB02", attachments: true)))));
    }

    /// <summary>
    /// The names of the people are in the table and their addresses are not. So a search for an address, or for its domain, is
    /// not told that the mail is no match; one for a name is.
    /// </summary>
    [Fact]
    public void AMailInTheOutbox_IsInDoubt_OnlyWhereItsAddressesAreAskedFor()
    {
        ComMailBrief? mail = Assert.Single(Page(Waiting("AB01")));
        Assert.True(MayMatch(mail, to: "erin@example.com"));
        Assert.True(MayMatch(mail, to: "example.org"));
        Assert.True(MayMatch(mail, query: "erin@example.com"));
        Assert.False(MayMatch(mail, to: "Erin"));
        Assert.False(MayMatch(mail, query: "invoice"));
        Assert.False(MayMatch(mail, from: "erin@example.com")); // Whoever sends it is known by the address too.

        // Everyone it goes to is known by an address.
        ComMailBrief? known = Assert.Single(Page(Waiting("AB02", to: "carol@example.com")));
        Assert.False(MayMatch(known, to: "erin@example.com"));
        Assert.False(MayMatch(known, query: "erin@example.com"));
    }

    [Fact]
    public void AFolderReadWhole_CountsByWhatWasRead_AndNotAtItsLimit()
    {
        foreach (string kind in new[] { OutlookComSession.WholeSweptFolderKind, OutlookComSession.DraftsFolderKind })
        {
            // The limit of new mail per folder, 2 here, is not this folder's: it has one of its own.
            object?[][] rows = Enumerable.Range(0, OutlookComSession.WholeFolderCap).Select(i => Waiting("AB" + i.ToString("X4"))).ToArray();
            List<ComMailBrief> waiting = PageOf(kind, OutlookComSession.WaitingMailTexts, rows).Select(m => m!).ToList();
            ComSweepResult sweep = new(waiting.Skip(1).ToList(), 1, 0);
            NewMailRead read = NewMailRead.Of(sweep, _ => Noon.AddDays(5), 2, time => time);
            Assert.Equal(OutlookComSession.WholeFolderCap - 1, read.CountReadWhole(Outbox));
            Assert.Null(read.CountReadWhole(TestFolders.FolderEntryId(Store, "Inbox")));
            Assert.True(read.HasRead("ab0002"));

            // Its time was up before the end: the same mails, and not all there are.
            Assert.Null(NewMailRead.Of(new ComSweepResult(sweep.Items, 1, 0, foldersStoppedInTime: new[] { Outbox }), _ => Noon, 2, time => time).CountReadWhole(Outbox));

            // It stopped at its limit, so there can be more: the folder goes by the index then.
            Assert.Null(NewMailRead.Of(new ComSweepResult(waiting, 1, 0), _ => Noon, 2, time => time).CountReadWhole(Outbox));
        }
    }
}
