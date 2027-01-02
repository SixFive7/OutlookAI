// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A search finds bounces, receipts, meeting requests and posts along with mail, whether the index has them or the check of
/// recent mail does. Otherwise a meeting request would be found only until the index takes it in. A hit that is no ordinary
/// mail says what it is.
/// <para>
/// The rule, its words and what each way to a hit does with it are tested here without Outlook. That a meeting request
/// really comes back is for the live tests.
/// </para>
/// </summary>
public sealed class ItemClassAdmissionTests
{
    /// <summary><c>Admits</c> cannot say no. Who narrows it has to change this test, which names what would be lost.</summary>
    [Fact]
    public void EveryClassTheOldFiltersDropped_IsAdmitted()
    {
        Assert.NotEmpty(MailItemAdmission.ClassesTheOldFiltersDropped);
        foreach (string dropped in MailItemAdmission.ClassesTheOldFiltersDropped)
        {
            Assert.True(
                MailItemAdmission.Admits(dropped),
                dropped + " is mail a user asks about by name; no tier may filter it out again.");
        }

        // Also a class that no list names.
        Assert.True(MailItemAdmission.Admits("IPM.Note"));
        Assert.True(MailItemAdmission.Admits("IPM.TaskRequest"));
        Assert.True(MailItemAdmission.Admits("IPM.Note.Microsoft.Voicemail.UM"));
        Assert.True(MailItemAdmission.Admits("IPM.Some.Class.Invented.In.2031"));
        Assert.True(MailItemAdmission.Admits(null));
        Assert.True(MailItemAdmission.Admits(string.Empty));
    }

    [Theory]
    [InlineData("IPM.Note", true)]
    [InlineData("ipm.note", true)]
    [InlineData("IPM.Note.SMIME", true)]
    [InlineData("IPM.Note.SMIME.MultipartSigned", true)]
    [InlineData("REPORT.IPM.Note.NDR", false)]
    [InlineData("IPM.Schedule.Meeting.Request", false)]
    [InlineData("IPM.Post", false)]
    [InlineData("IPM.Notification.Meeting", false)]
    [InlineData("IPM.Noteworthy", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void OrdinaryMail_IsPrefixMatchedAtAClassBoundary(string? messageClass, bool ordinary)
    {
        // Only whole parts of the name count. Compared as a whole, every signed mail would be reported as something special;
        // compared by its first letters alone, IPM.Notification.Meeting and IPM.Noteworthy would pass for mail.
        Assert.Equal(ordinary, MailItemAdmission.IsOrdinaryMailClass(messageClass));
    }

    /// <summary>Of a class that did not read nothing is said: to call the item ordinary mail would be a guess.</summary>
    [Fact]
    public void AnUnreadableClass_IsNeitherOrdinaryNorDescribed()
    {
        Assert.False(MailItemAdmission.IsOrdinaryMailClass(null));
        Assert.Null(MailItemAdmission.DescribeComItemClass(null));
        Assert.Null(MailItemAdmission.DescribeComItemClass("   "));
    }

    [Fact]
    public void ComHits_ReportTheirClassOnlyWhenItIsNotOrdinaryMail()
    {
        // Nearly every hit is ordinary mail, so the field stands only where there is something to say.
        Assert.Null(MailItemAdmission.DescribeComItemClass("IPM.Note"));
        Assert.Null(MailItemAdmission.DescribeComItemClass("IPM.Note.SMIME"));

        Assert.Equal("REPORT.IPM.Note.NDR", MailItemAdmission.DescribeComItemClass("REPORT.IPM.Note.NDR"));
        Assert.Equal(
            "IPM.Schedule.Meeting.Request",
            MailItemAdmission.DescribeComItemClass(" IPM.Schedule.Meeting.Request "));
    }

    [Fact]
    public void IndexHits_ReportAKindRatherThanAClass_BecauseTheIndexNeverOpensTheItem()
    {
        // Taken from System.Kind, which is no message class. The prefix says so.
        Assert.Equal("kind:calendar", MailItemAdmission.DescribeIndexRowClass(new[] { "calendar" }, false));
        Assert.Equal(
            "kind:calendar+document",
            MailItemAdmission.DescribeIndexRowClass(new[] { "calendar", "document" }, false));
        Assert.StartsWith(
            MailItemAdmission.IndexKindPrefix,
            MailItemAdmission.DescribeIndexRowClass(new[] { "contact" }, false),
            StringComparison.Ordinal);

        // Ordinary mail says nothing, whatever kind the row has besides.
        Assert.Null(MailItemAdmission.DescribeIndexRowClass(new[] { "email" }, false));
        Assert.Null(MailItemAdmission.DescribeIndexRowClass(new[] { "EMAIL" }, false));
        Assert.Null(MailItemAdmission.DescribeIndexRowClass(new[] { "document", "email" }, false));

        // isAttachmentHit says already what such a row is, and its kind is the attachment's, not the mail's.
        Assert.Null(MailItemAdmission.DescribeIndexRowClass(new[] { "picture" }, true));
    }

    [Fact]
    public void AnIndexRowWithNoKind_SaysSo_RatherThanSayingNothing()
    {
        // A hit without the field is ordinary mail, so a row whose kind is not known has to say that.
        Assert.Equal(MailItemAdmission.UnknownIndexKind, MailItemAdmission.DescribeIndexRowClass(null, false));
        Assert.Equal(
            MailItemAdmission.UnknownIndexKind,
            MailItemAdmission.DescribeIndexRowClass(Array.Empty<string>(), false));
        Assert.Equal(
            MailItemAdmission.UnknownIndexKind,
            MailItemAdmission.DescribeIndexRowClass(new[] { "  " }, false));
    }

    // ------------------------------------------------ the index and the check of recent mail

    /// <summary>
    /// Both ways in which a search asks the index keep a message of any kind. Only the look for the stores themselves asks for a
    /// kind, and no search uses that.
    /// </summary>
    [Fact]
    public void IndexTier_AdmitsMessageRowsOfEveryClass_InEverySearchShape()
    {
        const string messageUrl = "mapi16://{SID}/alice@example.com($ab12)/0/Inbox/item";

        foreach (KindFilter shape in new[] { KindFilter.MessagesAndAttachments, KindFilter.MessagesOnly })
        {
            foreach (string kind in new[] { "email", "calendar", "document", "communication" })
            {
                Assert.True(
                    IndexRowFilter.Keep(MapRow(messageUrl, kind), shape),
                    shape + " must admit a message row of kind " + kind);
            }

            Assert.True(IndexRowFilter.Keep(MapRow(messageUrl), shape), shape + " must admit a kindless message row");
        }
    }

    /// <summary>What the check of recent mail found carries its message class, so that the hit can say what it is.</summary>
    [Fact]
    public void SweepSnapshots_CarryTheMessageClass_SoAWidenedAnswerIsLegible()
    {
        ComMailBrief ndr = new ComMailBrief(
            "0000000000000000000000000000000000000000000000AB",
            "alice@example.com",
            null,
            "Inbox",
            "inbox",
            "Undeliverable: Invoice",
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            "REPORT.IPM.Note.NDR");

        Assert.Equal("REPORT.IPM.Note.NDR", ndr.MessageClass);
        Assert.Equal("REPORT.IPM.Note.NDR", MailItemAdmission.DescribeComItemClass(ndr.MessageClass));
    }

    // ------------------------------------------------ what the answer says about it

    /// <summary>
    /// One sentence, only when a hit is no ordinary mail. Without it an AI says "you have four mails about the invoice" of a
    /// list with a delivery receipt in it.
    /// </summary>
    [Fact]
    public void AnAnswerHoldingNonMail_SaysSo_AndNamesWhat()
    {
        string advice = MailService.DescribeNonMailHits(new[]
        {
            new HitSummary { Id = "h1" },
            new HitSummary { Id = "h2", ItemClass = "REPORT.IPM.Note.NDR" },
            new HitSummary { Id = "h3", ItemClass = "IPM.Schedule.Meeting.Request" },
            new HitSummary { Id = "h4", ItemClass = "kind:calendar" },
        })!;

        Assert.StartsWith("3 of these hits are not ordinary mail", advice, StringComparison.Ordinal);
        Assert.Contains("REPORT.IPM.Note.NDR", advice, StringComparison.Ordinal);
        Assert.Contains("IPM.Schedule.Meeting.Request", advice, StringComparison.Ordinal);
        Assert.Contains("kind:calendar", advice, StringComparison.Ordinal);
        Assert.Contains("itemClass", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AnOrdinaryAnswer_SaysNothing_SoTheSentenceCostsNothing()
    {
        Assert.Null(MailService.DescribeNonMailHits(null));
        Assert.Null(MailService.DescribeNonMailHits(Array.Empty<HitSummary>()));
        Assert.Null(MailService.DescribeNonMailHits(new[] { new HitSummary { Id = "h1" }, new HitSummary { Id = "h2" } }));
    }

    [Fact]
    public void TheClassListInTheSentence_IsCapped_AndSaysThatItIs()
    {
        // Every hit carries its own class; the sentence only points to them.
        List<HitSummary> hits = new List<HitSummary>();
        for (int i = 0; i < MailService.NonMailClassAdviceCap + 3; i++)
        {
            hits.Add(new HitSummary { Id = "h" + i, ItemClass = "IPM.Class." + i });
        }

        string advice = MailService.DescribeNonMailHits(hits)!;

        Assert.StartsWith(
            (MailService.NonMailClassAdviceCap + 3).ToString(System.Globalization.CultureInfo.InvariantCulture)
            + " of these hits are not ordinary mail",
            advice,
            StringComparison.Ordinal);
        Assert.Contains(", ...)", advice, StringComparison.Ordinal);
        Assert.DoesNotContain("IPM.Class." + MailService.NonMailClassAdviceCap, advice, StringComparison.Ordinal);
    }

    [Fact]
    public void ExactlyTheCapManyClasses_DoesNotClaimThereAreMore()
    {
        // Exactly as many as are named: "..." would say that there are more.
        List<HitSummary> hits = new List<HitSummary>();
        for (int i = 0; i < MailService.NonMailClassAdviceCap; i++)
        {
            hits.Add(new HitSummary { Id = "h" + i, ItemClass = "IPM.Class." + i });
        }

        string advice = MailService.DescribeNonMailHits(hits)!;

        Assert.DoesNotContain(", ...", advice, StringComparison.Ordinal);
        Assert.Contains("IPM.Class." + (MailService.NonMailClassAdviceCap - 1), advice, StringComparison.Ordinal);
    }

    [Fact]
    public void RepeatedClasses_AreNamedOnce_ButCountedEveryTime()
    {
        string advice = MailService.DescribeNonMailHits(new[]
        {
            new HitSummary { Id = "h1", ItemClass = "REPORT.IPM.Note.NDR" },
            new HitSummary { Id = "h2", ItemClass = "REPORT.IPM.Note.NDR" },
            new HitSummary { Id = "h3", ItemClass = "REPORT.IPM.Note.NDR" },
        })!;

        Assert.StartsWith("3 of these hits are not ordinary mail (REPORT.IPM.Note.NDR)", advice, StringComparison.Ordinal);
        Assert.DoesNotContain(", ...", advice, StringComparison.Ordinal);
    }

    private static IndexHit MapRow(string url, params string[] kinds)
    {
        Dictionary<string, object?> row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = url,
        };

        if (kinds.Length > 0)
        {
            row["System.Kind"] = kinds;
        }

        return IndexRowMapper.Map(row);
    }
}
