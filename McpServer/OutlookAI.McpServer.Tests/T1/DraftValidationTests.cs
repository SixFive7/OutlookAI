// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a draft operation refuses, it refuses before any COM work. The gateway here may not start Outlook, so a call that gets
/// as far as COM fails with another error than the one these tests ask for.
/// </summary>
public sealed class DraftValidationTests : IDisposable
{
    private readonly MailService _service = new(new ComGateway(allowStartingOutlook: false));

    public void Dispose()
    {
        _service.Dispose();
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void NewDraft_RequiresAccount(string? account)
    {
        Assert.Throws<ArgumentException>(() =>
            _service.NewDraft(account!, "a@b.example", null, "subject", "body", display: false));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData(" ; , ")]
    public void NewDraft_RequiresAtLeastOneToRecipient(string? to)
    {
        Assert.Throws<ArgumentException>(() =>
            _service.NewDraft("hub@example.com", to, null, "subject", "body", display: false));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("  ")]
    public void NewDraft_RequiresSubject(string? subject)
    {
        Assert.Throws<ArgumentException>(() =>
            _service.NewDraft("hub@example.com", "a@b.example", null, subject, "body", display: false));
    }

    [Fact]
    public void NewDraft_RejectsOverlongSubject()
    {
        string subject = new('x', MailService.SubjectCharsCap + 1);
        Assert.Throws<ArgumentException>(() =>
            _service.NewDraft("hub@example.com", "a@b.example", null, subject, "body", display: false));
    }

    // ------------------------------------------------- a subject that is too long
    //
    // new_draft does not say in its description that a subject has at most 255 characters, as the reply and forward tools do. So
    // the error has to hold all that a second try needs: the limit, and how long the subject was.

    /// <summary>Every way to give a draft a subject.</summary>
    private static readonly string[] SubjectCapPaths = { "new", "reply", "replyall", "forward", "update" };

    private ArgumentException RejectOverlongSubject(string path, int length)
    {
        string subject = new('x', length);
        return Assert.Throws<ArgumentException>(() =>
        {
            switch (path)
            {
                case "new":
                    _service.NewDraft("hub@example.com", "a@b.example", null, subject, "body", display: false);
                    break;
                case "update":
                    _service.UpdateDraft("h424242", subject: subject, display: false);
                    break;
                default:
                    CallDerived(path, subject, importance: null);
                    break;
            }
        });
    }

    [Fact]
    public void OverlongSubject_IsRefusedWithAnErrorTheModelCanSelfCorrectFrom_OnEveryDraftPath()
    {
        int supplied = MailService.SubjectCharsCap + 57;
        foreach (string path in SubjectCapPaths)
        {
            string message = RejectOverlongSubject(path, supplied).Message;

            DraftRefusals.AssertOverlongSubjectMessage(message, supplied);

            // Its length says all there is to say, and an error is no place to give content back.
            Assert.DoesNotContain(new string('x', 40), message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void OverlongSubject_IsRefusedIdentically_ByEveryDraftPath()
    {
        // Different answers to one mistake would tell a model that the limit depends on the tool it picked.
        string[] messages = SubjectCapPaths
            .Select(path => RejectOverlongSubject(path, MailService.SubjectCharsCap + 1).Message)
            .Distinct(StringComparer.Ordinal)
            .ToArray();

        string only = Assert.Single(messages);
        Assert.StartsWith(
            MailService.BuildOverlongSubjectMessage(MailService.SubjectCharsCap + 1),
            only,
            StringComparison.Ordinal);
    }

    [Fact]
    public void OverlongSubject_ReportsTheLengthItWasActuallyGiven()
    {
        Assert.Contains("256 characters supplied", MailService.BuildOverlongSubjectMessage(256), StringComparison.Ordinal);
        Assert.Contains("9001 characters supplied", MailService.BuildOverlongSubjectMessage(9001), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("  ")]
    public void NewDraft_RequiresBody(string? body)
    {
        Assert.Throws<ArgumentException>(() =>
            _service.NewDraft("hub@example.com", "a@b.example", null, "subject", body, display: false));
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ")]
    public void ReplyDraft_RequiresId(string? id)
    {
        Assert.Throws<ArgumentException>(() => _service.ReplyDraft(id!, "body", replyAll: false, display: false));
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ")]
    public void ReplyDraft_RequiresBody(string? body)
    {
        Assert.Throws<ArgumentException>(() => _service.ReplyDraft("h1", body, replyAll: false, display: false));
    }

    // --------------------------------------------- update_draft / discard_draft

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void UpdateDraft_RequiresAnId(string? id)
    {
        Assert.Throws<ArgumentException>(() => _service.UpdateDraft(id!, subject: "s", display: false));
    }

    [Fact]
    public void UpdateDraft_WithNoChangeRequested_IsRejectedBeforeAnyIdResolution()
    {
        // An update without a change would still open the draft and save it again: a write for nothing.
        ArgumentException ex = Assert.Throws<ArgumentException>(() => _service.UpdateDraft("h424242", display: false));
        Assert.Contains("Nothing to update", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_BothBodyForms_AreMutuallyExclusive()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", body: "text", bodyHtml: "<p>x</p>", display: false));
        Assert.Contains("mutually exclusive", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_BlankSubject_IsRejected_RatherThanClearingTheSubject()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", subject: "   ", display: false));
        Assert.Contains("must not be blank", ex.Message, StringComparison.Ordinal);
    }

    /// <summary>A blank body is refused: whether the text is to go or to stay cannot be told from it.</summary>
    [Theory]
    [InlineData("", null)]
    [InlineData(" \n", null)]
    [InlineData(null, "")]
    [InlineData("", " ")]
    public void UpdateDraft_BlankBody_IsRejected_AlsoBesideAnotherChange(string? body, string? bodyHtml)
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", body: body, bodyHtml: bodyHtml, subject: "New subject", display: false));
        Assert.Contains("must not be blank", ex.Message, StringComparison.Ordinal);
        Assert.Contains("omit them to keep the draft's text", ex.Message, StringComparison.Ordinal);
    }

    /// <summary>An object is named by its whole marker, because the numbers change with the draft.</summary>
    [Fact]
    public void UpdateDraft_AnEmptyNameOfAnObject_IsRejected_WithAWholeMarkerAsTheExample()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", removeObjects: new[] { " " }, display: false));
        Assert.Contains("\"[[table:2 holding: Item | Cost]]\"", ex.Message, StringComparison.Ordinal);
        Assert.Contains("[[table:2 holding: Item | Cost]]", BudgetCompositionTests.ParameterDescription(nameof(Tools.OutlookTools.UpdateDraft), "remove_objects"), StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_OverlongSubject_IsRejected()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", subject: new string('s', MailService.SubjectCharsCap + 1), display: false));
        Assert.Contains("too long", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_EmptyToList_IsRejected_BecauseToIsReplaceNotAppend()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", to: " ; , ", display: false));
        Assert.Contains("REPLACES the To list", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_EmptyCcOrBcc_IsAccepted_BecauseThatIsHowYouClearThem()
    {
        // An empty cc or bcc replaces the list with nothing. Only the id is refused here.
        foreach (Func<UpdateDraftOutcome> call in new Func<UpdateDraftOutcome>[]
                 {
                     () => _service.UpdateDraft("h424242", cc: "", display: false),
                     () => _service.UpdateDraft("h424242", bcc: "", display: false),
                 })
        {
            ArgumentException ex = Assert.Throws<ArgumentException>(() => call());
            Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void UpdateDraft_InvalidImportance_IsRejectedBeforeAnyComWork()
    {
        Assert.Throws<ArgumentException>(() => _service.UpdateDraft("h424242", importance: "urgent", display: false));
    }

    [Fact]
    public void UpdateDraft_BadAttachmentPath_IsRejectedBeforeAnyComWork()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft("h424242", attachments: new[] { "relative.pdf" }, display: false));
        Assert.Contains("absolute path", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateDraft_AcceptedArguments_ReachIdResolution_ProvingTheyPassedValidation()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => _service.UpdateDraft(
                "h424242", body: "new text", subject: "New subject", to: "a@b.example",
                importance: "high", requestReadReceipt: true,
                removeAttachments: new[] { "old.pdf" }, display: false));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void DiscardDraft_RequiresAnId(string? id)
    {
        Assert.Throws<ArgumentException>(() => _service.DiscardDraft(id!));
    }

    [Fact]
    public void DiscardDraft_UnknownHitId_FailsIdResolution()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() => _service.DiscardDraft("h424242"));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DiscardDraft_EntryIdNotFromThisServer_IsRefusedBeforeAnyComWork()
    {
        // discard_draft deletes only what this server made or changed. Any other EntryID is refused by the registry, before
        // Outlook is asked.
        DraftRefusedException ex = Assert.Throws<DraftRefusedException>(
            () => _service.DiscardDraft(new string('A', 96)));

        Assert.Equal("not_created_by_this_server", ex.Reason);
        Assert.Contains("not made or revised by this server session", ex.Message, StringComparison.Ordinal);
        Assert.Contains("Ask the user to delete it in Outlook", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task DiscardDraft_EntryIdNotFromThisServer_ReachesTheCallerAsDraftRefused_AndIsAuditedInTheThrowawayLog()
    {
        // The same refusal as its caller gets it, and its line in the audit log. It runs in this process, whose log is a
        // throwaway one: a server process cannot be redirected and would write into the real log of the machine.
        string entryId = RandomRawEntryId();

        CallToolResult result = await OutlookTools.GuardAsync(CancellationToken.None, () => _service.DiscardDraft(entryId));

        Assert.True(result.IsError);
        string text = Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text;
        using (JsonDocument payload = JsonDocument.Parse(text))
        {
            JsonElement error = payload.RootElement.GetProperty("error");
            Assert.Equal("DraftRefused", error.GetProperty("type").GetString());
            Assert.Equal("not_created_by_this_server", error.GetProperty("reason").GetString());
            Assert.Equal(MutationOutcome.Unchanged, error.GetProperty("outcome").GetString());
            string message = error.GetProperty("message").GetString()!;
            Assert.Contains("not made or revised by this server session", message, StringComparison.Ordinal);
            Assert.Contains("Ask the user to delete it in Outlook", message, StringComparison.Ordinal);
        }

        Assert.True(OutlookAI.Core.Audit.AuditLog.IsRedirected, "not redirected - the refusal above went to the real log");
        string[] lines = File.ReadAllText(OutlookAI.Core.Audit.AuditLog.EffectiveLogPath)
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
        Assert.Single(lines, line =>
            line.Contains(" op=discard_draft_refused ", StringComparison.Ordinal)
            && line.Contains("entryId=\"" + entryId + "\"", StringComparison.Ordinal)
            && line.Contains("reason=\"not_created_by_this_server\"", StringComparison.Ordinal));
    }

    /// <summary>Looks like an EntryID, and no draft tool returned it. Another one each call, so that its audit line can be counted.</summary>
    private static string RandomRawEntryId()
    {
        return (Guid.NewGuid().ToString("N") + Guid.NewGuid().ToString("N") + Guid.NewGuid().ToString("N")).ToUpperInvariant();
    }

    [Fact]
    public void DiscardDraft_RegistryStartsEmpty_SoAFreshServerCanDeleteNothing()
    {
        // After a restart the server may not delete what it cannot vouch for.
        Assert.Equal(0, _service.DraftRegistry.Count);
    }

    [Fact]
    public void ReplyDraft_UnknownHitId_ThrowsInstructiveArgumentError()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            _service.ReplyDraft("h424242", "body", replyAll: true, display: false));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData(" ; ")]
    public void ForwardDraft_RequiresToRecipients(string? to)
    {
        Assert.Throws<ArgumentException>(() => _service.ForwardDraft("h1", "body", to, display: false));
    }

    [Fact]
    public void ForwardDraft_RequiresBody()
    {
        Assert.Throws<ArgumentException>(() => _service.ForwardDraft("h1", " ", "a@b.example", display: false));
    }

    [Fact]
    public void ForwardDraft_UnknownHitId_ThrowsInstructiveArgumentError()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            _service.ForwardDraft("h424242", "body", "a@b.example", display: false));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------- importance, and a subject on a reply or a forward

    [Theory]
    [InlineData("low", 0)]
    [InlineData("normal", 1)]
    [InlineData("high", 2)]
    [InlineData("HIGH", 2)]
    [InlineData("  High  ", 2)]
    public void ParseImportance_MapsTheThreeWireValues(string importance, int expected)
    {
        Assert.Equal(expected, MailService.ParseImportance(importance));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void ParseImportance_BlankLeavesOutlookDefault(string? importance)
    {
        Assert.Null(MailService.ParseImportance(importance));
    }

    [Theory]
    [InlineData("urgent")]
    [InlineData("2")]
    [InlineData("medium")]
    public void ParseImportance_RejectsUnknownValue_ListingTheAllowedOnes(string importance)
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() => MailService.ParseImportance(importance));
        Assert.Contains("low", ex.Message, StringComparison.Ordinal);
        Assert.Contains("normal", ex.Message, StringComparison.Ordinal);
        Assert.Contains("high", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void NewDraft_RejectsUnknownImportance_BeforeAnyComWork()
    {
        Assert.Throws<ArgumentException>(() => _service.NewDraft(
            "hub@example.com", "a@b.example", null, "subject", "body", display: false, signature: null,
            bcc: null, importance: "urgent"));
    }

    [Theory]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void DerivedDrafts_RejectUnknownImportance_BeforeAnyComWork(string kind)
    {
        Assert.Throws<ArgumentException>(() => CallDerived(kind, subject: null, importance: "urgent"));
    }

    [Theory]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void DerivedDrafts_RejectOverlongSubjectOverride_BeforeAnyComWork(string kind)
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            CallDerived(kind, subject: new string('x', MailService.SubjectCharsCap + 1), importance: null));
        Assert.Contains("subject", ex.Message, StringComparison.OrdinalIgnoreCase);

        // The limit the service holds to, not a number somebody typed here.
        Assert.Contains(
            "max " + MailService.SubjectCharsCap.ToString(System.Globalization.CultureInfo.InvariantCulture)
            + " characters",
            ex.Message,
            StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void DerivedDrafts_AcceptASubjectOverrideExactlyAtTheCap_AndFailOnlyOnTheUnknownId(string kind)
    {
        // A subject of exactly the limit is taken: only the unknown id is refused, which is looked up after the checks.
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            CallDerived(kind, subject: new string('x', MailService.SubjectCharsCap), importance: null));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    // ---------------------------------------------------------------- body / body_html

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void ExactlyOneBodyForm_IsRequired_AndTheErrorNamesBoth(string kind)
    {
        ArgumentException missing = Assert.Throws<ArgumentException>(() => CallWithBody(kind, body: null, bodyHtml: null));
        Assert.Contains("body", missing.Message, StringComparison.Ordinal);
        Assert.Contains("body_html", missing.Message, StringComparison.Ordinal);

        ArgumentException both = Assert.Throws<ArgumentException>(() => CallWithBody(kind, body: "text", bodyHtml: "<p>html</p>"));
        Assert.Contains("mutually exclusive", both.Message, StringComparison.Ordinal);
        Assert.Contains("body_html", both.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void BodyHtmlWithNothingVisible_IsRejectedBeforeAnyComWork(string kind)
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            CallWithBody(kind, body: null, bodyHtml: "<script>alert(1)</script><!-- nothing -->"));

        Assert.Contains("no usable content", ex.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("new")]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void OversizeBodyHtml_IsRejectedBeforeAnyComWork(string kind)
    {
        string huge = "<p>" + new string('a', OutlookAI.Core.Text.HtmlFragmentNormalizer.MaxInputChars) + "</p>";

        ArgumentException ex = Assert.Throws<ArgumentException>(() => CallWithBody(kind, body: null, bodyHtml: huge));

        Assert.Contains("body_html", ex.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("reply")]
    [InlineData("replyall")]
    [InlineData("forward")]
    public void AcceptedBodyHtml_PassesValidation_AndOnlyThenReachesIdResolution(string kind)
    {
        // A good fragment gets past every check of the body, and only the unknown id is refused. new_draft checks nothing after
        // the body before it goes to COM, so the wire tests and the live tests have its case.
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            CallWithBody(kind, body: null, bodyHtml: "<h1>Title</h1><p>Hello</p>"));

        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }

    private void CallWithBody(string kind, string? body, string? bodyHtml)
    {
        switch (kind)
        {
            case "new":
                _service.NewDraft("hub@example.com", "a@b.example", null, "subject", body, display: false,
                    signature: null, bcc: null, importance: null, requestReadReceipt: null, bodyHtml: bodyHtml);
                break;
            case "reply":
                _service.ReplyDraft("h424242", body, replyAll: false, display: false, signature: null,
                    cc: null, bcc: null, subject: null, importance: null, requestReadReceipt: null, bodyHtml: bodyHtml);
                break;
            case "replyall":
                _service.ReplyDraft("h424242", body, replyAll: true, display: false, signature: null,
                    cc: null, bcc: null, subject: null, importance: null, requestReadReceipt: null, bodyHtml: bodyHtml);
                break;
            default:
                _service.ForwardDraft("h424242", body, "a@b.example", display: false, signature: null,
                    cc: null, bcc: null, subject: null, importance: null, requestReadReceipt: null, bodyHtml: bodyHtml);
                break;
        }
    }

    private void CallDerived(string kind, string? subject, string? importance)
    {
        switch (kind)
        {
            case "reply":
                _service.ReplyDraft("h424242", "body", replyAll: false, display: false, signature: null,
                    cc: null, bcc: null, subject: subject, importance: importance);
                break;
            case "replyall":
                _service.ReplyDraft("h424242", "body", replyAll: true, display: false, signature: null,
                    cc: null, bcc: null, subject: subject, importance: importance);
                break;
            default:
                _service.ForwardDraft("h424242", "body", "a@b.example", display: false, signature: null,
                    cc: null, bcc: null, subject: subject, importance: importance);
                break;
        }
    }
}
