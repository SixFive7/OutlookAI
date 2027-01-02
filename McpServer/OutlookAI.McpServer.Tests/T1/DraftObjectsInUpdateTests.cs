// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What <c>update_draft</c> may take out of a draft beside its text: the tables an earlier body of this session brought in,
/// and what the caller names. Everything else is asked to stay, and the answer lists it.
/// </summary>
public sealed class DraftObjectsInUpdateTests
{
    private const string DraftId = "AB01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30AB31CD32EF33AB34CD35EF36AB37CD38EF39AB40";

    private const string MovedId = "CD" + "01CD02EF03AB04CD05EF06AB07CD08EF09AB10CD11EF12AB13CD14EF15AB16CD17EF18AB19CD20"
        + "EF21AB22CD23EF24AB25CD26EF27AB28CD29EF30AB31CD32EF33AB34CD35EF36AB37CD38EF39AB40";

    private const string First = "<p>Costs</p><table><tr><td>Rent</td><td>100</td></tr></table>";
    private const string Second = "<table><tr><td>Rent</td><td>90</td></tr></table>";

    [Fact]
    public void ABodysTables_AreTheOnesTheNextBodyReplaces_AndNoOthers()
    {
        Session session = new();
        using MailService service = new(new DirectGateway(session.AsSession));

        _ = service.UpdateDraft(DraftId, bodyHtml: First);
        Assert.Empty(session.Body!.Options.OwnTables);

        _ = service.UpdateDraft(DraftId, bodyHtml: Second);
        Assert.Equal(TableContent.InHtml(First), session.Body!.Options.OwnTables);

        // Nothing written, nothing forgotten; and a body of plain text replaces the table as well.
        _ = service.UpdateDraft(DraftId, subject: "Other subject");
        _ = service.UpdateDraft(DraftId, body: "No table any more");
        Assert.Equal(TableContent.InHtml(Second), session.Body!.Options.OwnTables);

        _ = service.UpdateDraft(DraftId, body: "Again");
        Assert.Empty(session.Body!.Options.OwnTables);
        Assert.Empty(session.Body!.Options.Remove);
    }

    [Fact]
    public void ATableIsStillTheServers_AfterTheDraftsIdChanged()
    {
        Session session = new() { IdAfter = MovedId };
        using MailService service = new(new DirectGateway(session.AsSession));

        _ = service.UpdateDraft(DraftId, bodyHtml: First);
        _ = service.UpdateDraft(MovedId, body: "New");

        Assert.Equal(TableContent.InHtml(First), session.Body!.Options.OwnTables);
    }

    /// <summary>
    /// The user can bring a discarded draft back, and a draft can be moved. It is still this server's then, and so is its table.
    /// </summary>
    [Theory]
    [InlineData("discarded")]
    [InlineData("moved")]
    public void ATableIsStillTheServers_AfterTheDraftWentToAnotherFolder(string how)
    {
        Session session = new();
        using MailService service = new(new DirectGateway(session.AsSession));
        _ = service.UpdateDraft(DraftId, bodyHtml: First);

        string now = how == "discarded"
            ? service.DiscardDraft(DraftId).NewEntryId!
            : Assert.Single(service.MoveMail([DraftId], TestFolders.FolderId("Work", "Projects")).Items).NewEntryId!;
        Assert.Equal(MovedId, now);
        session.IdAfter = now;
        _ = service.UpdateDraft(now, body: "New");

        Assert.Equal(TableContent.InHtml(First), session.Body!.Options.OwnTables);
        Assert.Equal("discarded", service.DiscardDraft(now).Status);
    }

    /// <summary>Such an update asks to be repeated, and the draft holds its table by then.</summary>
    [Fact]
    public void ATableIsTheServers_AlsoWhenTheDraftIsNotWhatWasAsked()
    {
        Session session = new() { ReadsBackWrong = true };
        using MailService service = new(new DirectGateway(session.AsSession));

        DraftRefusedException refused = Assert.Throws<DraftRefusedException>(() => service.UpdateDraft(DraftId, bodyHtml: First, to: "bob@example.com"));
        Assert.Equal(DraftNotAsAsked.Reason, refused.Reason);
        session.ReadsBackWrong = false;
        _ = service.UpdateDraft(DraftId, bodyHtml: Second);

        Assert.Null(session.Resume);
        Assert.Equal(TableContent.InHtml(First), session.Body!.Options.OwnTables);
    }

    [Fact]
    public void ARepeatThatFinishesAnInterruptedUpdate_ReplacesTheTablesThatOneMayHaveWritten()
    {
        Session session = new();
        using MailService service = new(new DirectGateway(session.AsSession));
        _ = service.UpdateDraft(DraftId, bodyHtml: First);

        session.Dies = true;
        _ = Assert.Throws<OperationOutcomeException>(() => service.UpdateDraft(DraftId, bodyHtml: Second));
        session.Dies = false;
        _ = service.UpdateDraft(DraftId, bodyHtml: Second);

        Assert.NotNull(session.Resume);
        Assert.Equal(TableContent.InHtml(First).Concat(TableContent.InHtml(Second)), session.Body!.Options.OwnTables);
    }

    [Fact]
    public void ObjectsAreTakenOut_WhenTheyAreNamed_WithOrWithoutANewText()
    {
        Session session = new()
        {
            Report = new DraftWriteReport(new[] { "[[picture:1]]" }, new[] { "[[table:2 holding: a | b]]" }, 0, Array.Empty<int>(), Array.Empty<string>(), false),
        };
        using MailService service = new(new DirectGateway(session.AsSession));

        // The text that stays has the server's own table in it, which nobody asked to go.
        _ = service.UpdateDraft(DraftId, bodyHtml: First);
        UpdateDraftOutcome alone = service.UpdateDraft(DraftId, removeObjects: new[] { "table:2" });
        Assert.True(session.Body!.LeavesText);
        Assert.Empty(session.Body.Options.OwnTables);
        Assert.Equal(new[] { "table:2" }, session.Body.Options.Remove);
        Assert.Null(alone.BodyFormat);
        Assert.Equal(new[] { "[[picture:1]]" }, alone.ObjectsKept);
        Assert.Equal(new[] { "[[table:2 holding: a | b]]" }, alone.ObjectsRemoved);
        Assert.Contains("remove_objects", alone.ObjectsAdvice, StringComparison.Ordinal);

        UpdateDraftOutcome withText = service.UpdateDraft(DraftId, body: "New", removeObjects: new[] { "picture:1", "table:2" });
        Assert.False(session.Body!.LeavesText);
        Assert.Equal(TableContent.InHtml(First), session.Body.Options.OwnTables);
        Assert.Equal("New", session.Body.Text);
        Assert.Equal(new[] { "picture:1", "table:2" }, session.Body.Options.Remove);
        Assert.Equal("text", withText.BodyFormat);

        _ = Assert.Throws<ArgumentException>(() => service.UpdateDraft(DraftId, removeObjects: new[] { "table:2", " " }));
        _ = Assert.Throws<ArgumentException>(() => service.UpdateDraft(DraftId));
    }

    [Fact]
    public void AnInterruptedRemoval_IsNotOfferedForARepeat_BecauseTheNumbersMoveOn()
    {
        Session session = new() { Dies = true };
        using MailService service = new(new DirectGateway(session.AsSession));

        OperationOutcomeException unknown = Assert.Throws<OperationOutcomeException>(
            () => service.UpdateDraft(DraftId, body: "New", removeObjects: new[] { "picture:1" }));

        Assert.Contains("Do NOT simply retry it", unknown.Message, StringComparison.Ordinal);
        session.Dies = false;
        _ = service.UpdateDraft(DraftId, body: "New", removeObjects: new[] { "picture:1" });
        Assert.Null(session.Resume);
    }

    [Fact]
    public void TheAdvice_SaysWhatStayed_WhatWasNotMoved_AndWhichMarkersNamedNothing()
    {
        Assert.Null(MailService.DescribeObjects(null));
        Assert.Null(MailService.DescribeObjects(DraftWriteReport.Nothing));

        string advice = MailService.DescribeObjects(new DraftWriteReport(
            new[] { "[[picture:1]]" }, Array.Empty<string>(), 0, new[] { 2, 3 }, new[] { "[[chart:9]]" }, false))!;

        Assert.Contains("objectsKept", advice, StringComparison.Ordinal);
        Assert.Contains("number 2, number 3", advice, StringComparison.Ordinal);
        Assert.Contains("[[chart:9]]", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void WhatGoesAndWhatStayed_CrossTheComHostsPipe()
    {
        ComDraftBody[] bodies =
        {
            ComDraftBody.FromHtml("<p>x</p>").With(new DraftWriteOptions(new[] { "table:1" }, new[] { "ab", "cd" })),
            ComDraftBody.NoText(new DraftWriteOptions(new[] { "picture:2" }, Array.Empty<string>())),
            ComDraftBody.FromText("plain"),
        };
        foreach (ComDraftBody body in bodies)
        {
            ComDraftBody read = JsonSerializer.Deserialize<ComDraftBody>(JsonSerializer.Serialize(body, ComHostProtocol.Json), ComHostProtocol.Json)!;
            Assert.Equal((body.IsHtml, body.Html, body.Text, body.LeavesText), (read.IsHtml, read.Html, read.Text, read.LeavesText));
            Assert.Equal(body.Options.Remove, read.Options.Remove);
            Assert.Equal(body.Options.OwnTables, read.Options.OwnTables);
            Assert.Equal(body.Options.ReadsTokens, read.Options.ReadsTokens);
        }

        Assert.False(ComDraftBody.FromText("plain").Options.ReadsTokens);

        DraftWriteReport report = new(new[] { "[[picture:1]]" }, new[] { "[[table:2]]" }, 3, new[] { 4 }, new[] { "[[chart:9]]" }, true);
        ComDraftUpdateResult result = JsonSerializer.Deserialize<ComDraftUpdateResult>(
            JsonSerializer.Serialize(Updated(DraftId, report), ComHostProtocol.Json), ComHostProtocol.Json)!;
        Assert.Equal(report.Kept, result.Objects!.Kept);
        Assert.Equal(report.Removed, result.Objects.Removed);
        Assert.Equal(report.OutOfOrder, result.Objects.OutOfOrder);
        Assert.Equal(report.UnknownTokens, result.Objects.UnknownTokens);
        Assert.Equal((3, true), (result.Objects.ShapesRemoved, result.Objects.PartlyChanged));
    }

    [Fact]
    public void TheRegistry_ForgetsADraftsTables_WithTheDraft()
    {
        ServerDraftRegistry registry = new();
        registry.RememberTables("AA", new[] { "x" });
        Assert.Empty(registry.TablesOf("AA"));

        registry.Register("AA");
        registry.RememberTables("AA", new[] { "x" });
        registry.Replace("AA", "BB");
        Assert.Empty(registry.TablesOf("AA"));
        Assert.Equal(new[] { "x" }, registry.TablesOf(" bb "));

        registry.Register("BB");
        Assert.Equal(new[] { "x" }, registry.TablesOf("BB"));

        // A move takes the record along, and makes no draft of this server of a mail that was none.
        registry.Follow("BB", "CC");
        registry.Follow("DD", "EE");
        Assert.Equal(new[] { "x" }, registry.TablesOf("CC"));
        Assert.Equal((false, false), (registry.Contains("BB"), registry.Contains("EE")));
        registry.Follow("CC", "BB");
        registry.Forget("BB");
        registry.Register("BB");
        Assert.Empty(registry.TablesOf("BB"));
    }

    private static ComDraftUpdateResult Updated(string id, DraftWriteReport? report)
    {
        ComDraftInfo info = new(
            id, "Work", "store-work", "Drafts", "folder-drafts", "A subject",
            "someone@example.com", "01CA", "conv-1", Array.Empty<ComRecipientInfo>(), "A subject");
        return new ComDraftUpdateResult(
            info, new[] { "body" }, Array.Empty<string>(), Array.Empty<ComAttachmentInfo>(), Array.Empty<string>(),
            Array.Empty<string>(), Array.Empty<string>(), true, true, false, null, false, null, null, objects: report);
    }

    /// <summary>A session that remembers the body it was given, and dies as a killed COM host does when told to.</summary>
    private sealed class Session
    {
        internal Session() => AsSession = ForwardingSession.Create(Handle, defaultsForTheRest: true);

        internal IOutlookSession AsSession { get; }

        internal bool Dies { get; set; }

        /// <summary>The draft was changed and saved, and reading it back found something else than was asked.</summary>
        internal bool ReadsBackWrong { get; set; }

        internal string IdAfter { get; set; } = DraftId;

        internal DraftWriteReport? Report { get; init; }

        internal ComDraftBody? Body { get; private set; }

        internal ComDraftUpdateResume? Resume { get; private set; }

        private object? Handle(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryDiscardDraft):
                    return new ComDraftDiscardResult(DraftId, MovedId, "Work", "Drafts", "Deleted Items", "A subject");
                case nameof(IOutlookSession.TryMoveItemToFolder):
                    return new ComMoveItemResult(DraftId, MovedId, "Work", "Drafts", "Projects", Array.Empty<string>());
                case nameof(IOutlookSession.TryUpdateDraft):
                    Body = args?[2] as ComDraftBody ?? Body;
                    Resume = args?[12] as ComDraftUpdateResume;
                    if (ReadsBackWrong)
                    {
                        args![^1] = ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, DraftPart.Recipients);
                        return null;
                    }

                    return Dies ? throw new TimeoutException("Outlook did not respond.") : Updated(IdAfter, Report);
                default:
                    return null;
            }
        }
    }
}
