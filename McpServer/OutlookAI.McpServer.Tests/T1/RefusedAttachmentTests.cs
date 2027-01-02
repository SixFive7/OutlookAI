// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A file that passed every check and that Outlook itself still refuses to attach: the draft stands without it, the answer
/// names it, as an error for a tool that makes a draft, and a file it was to replace stays on the draft. Otherwise the draft
/// would have neither the old file nor the new one.
/// </summary>
public sealed class RefusedAttachmentTests : IDisposable
{
    private const string Refused = "report.pdf";

    private static readonly string DraftId = string.Concat(Enumerable.Repeat("CD02EF03AB04", 8)) + "00000000";

    private readonly string _directory = Directory.CreateTempSubdirectory("OutlookAI-McpTest-refused-").FullName;

    private string RefusedPath => Path.Combine(_directory, Refused);

    public RefusedAttachmentTests()
    {
        File.WriteAllText(RefusedPath, "payload");
    }

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Fact]
    public void AReplacementOutlookRefuses_LeavesTheOldFileOnTheDraft()
    {
        FakeMail draft = new FakeMail("Report.pdf", "terms.txt");
        string[] before = { "Report.pdf", "terms.txt" };
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            before, before, new[] { @"C:\x\report.pdf", @"C:\x\terms.txt" }, new[] { Refused, "terms.txt" });

        (List<string> added, List<string> failed, List<string> removed) = OutlookComSession.ApplyAttachments(draft, plan);

        Assert.Equal(new[] { "terms.txt" }, added);
        Assert.Equal(new[] { Refused }, failed);
        Assert.Equal(new[] { "terms.txt" }, removed);
        Assert.Equal(new[] { "Report.pdf (old)", "terms.txt" }, draft.Attachments.Files);
    }

    [Fact]
    public void UpdateDraft_SaysWhichFileStayed_AndDoesNotSayItWasNotFound()
    {
        using MailService service = Service();

        UpdateDraftOutcome updated = service.UpdateDraft(
            DraftId, attachments: new[] { RefusedPath }, removeAttachments: new[] { Refused, "never-attached.pdf" });

        Assert.Equal(new[] { Refused }, updated.AttachmentsFailed);
        Assert.Equal(new[] { Refused }, updated.AttachmentsKept);
        Assert.Equal(new[] { "never-attached.pdf" }, updated.AttachmentsNotFound);
    }

    [Theory]
    [InlineData("new_draft")]
    [InlineData("reply_draft")]
    [InlineData("replyall_draft")]
    [InlineData("forward_draft")]
    public void AToolThatMakesADraft_NamesTheFileOutlookRefused(string tool)
    {
        using MailService service = Service();
        string[] files = { RefusedPath };

        OperationOutcomeException error = Assert.Throws<OperationOutcomeException>(() => tool switch
        {
            "new_draft" => service.NewDraft("alice@example.com", "bob@example.com", null, "A subject", "Hello", attachments: files),
            "forward_draft" => service.ForwardDraft(DraftId, "Hello", "bob@example.com", attachments: files),
            _ => service.ReplyDraft(DraftId, "Hello", replyAll: tool == "replyall_draft", attachments: files),
        });

        Assert.Equal(MutationOutcome.Applied, error.Outcome);
        Assert.Contains("What differs: attachments. Outlook refused to attach: " + Refused + ".", error.Message, StringComparison.Ordinal);
        Assert.Contains(DraftId, error.Message, StringComparison.Ordinal);
        AuditLogEntry line = Assert.Single(AuditLogReader.Read(
            AuditLog.EffectiveLogPath, new AuditLogFilter(null, null, new[] { tool + "_refused" }, DraftId), 1).Entries);
        Assert.Contains(line.Fields, f => f.Key == "attachmentsFailed" && f.Value == "1");
        Assert.DoesNotContain(line.Fields, f => f.Value?.Contains(Refused, StringComparison.Ordinal) == true);
    }

    /// <summary>
    /// An update that went well but for the file says so in its answer. One that is not what was asked for another reason is
    /// an error, and names the file there.
    /// </summary>
    [Fact]
    public void AnUpdate_IsNotAnErrorForARefusedFileAlone_AndNamesItWhenItIsOne()
    {
        DraftExpectation asked = new() { Subject = "The plan", RefusedFiles = new[] { Refused }, RefusedFilesAreAnError = false };

        Assert.Empty(DraftReadBack.Differences(asked, new StoredDraft { Subject = "The plan", Attachments = 0 }));
        IReadOnlyList<string> parts = DraftReadBack.Differences(asked, new StoredDraft { Subject = "Another", Attachments = 0 });
        Assert.Equal(new[] { DraftPart.Subject }, parts);

        string id = Guid.NewGuid().ToString("N");
        DraftRefusedException? error = DraftNotAsAsked.OfAnUpdatedDraft(
            ComErrorTokens.With(ComErrorTokens.DraftNotAsAsked, DraftReadBack.Write(parts, asked)), id);
        Assert.Contains("What differs: subject.", error!.Message, StringComparison.Ordinal);
        Assert.Contains("Outlook refused to attach: " + Refused + ".", error.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(Refused, Assert.Single(AuditLines.Of(id)), StringComparison.Ordinal);
    }

    /// <summary>A service over an Outlook that makes and revises the draft, and refuses <see cref="Refused"/>.</summary>
    private static MailService Service()
    {
        return new MailService(new DirectGateway(ForwardingSession.Create(Answer, defaultsForTheRest: true)));

        static object? Answer(MethodInfo method, object?[]? args)
        {
            string[] none = Array.Empty<string>();
            string[] refused = { Refused };
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryGetMailInfo):
                    return Snapshot();
                case nameof(IOutlookSession.SnapshotAttachmentsById):
                    return Array.Empty<ComAttachmentInfo>();
                case nameof(IOutlookSession.TryCreateNewDraft):
                case nameof(IOutlookSession.TryCreateDerivedDraft):
                    // The two out arguments: the saved draft's id, and what reading it back found.
                    args![^2] = DraftId;
                    args[^1] = ComErrorTokens.With(
                        ComErrorTokens.DraftNotAsAsked, DraftReadBack.Write(new[] { DraftPart.Attachments }, new DraftExpectation { RefusedFiles = refused }));
                    return null;
                case nameof(IOutlookSession.TryUpdateDraft):
                    return new ComDraftUpdateResult(
                        Snapshot(), none, none, new[] { new ComAttachmentInfo(1, "Report.pdf", 64) },
                        attachmentsAdded: none, attachmentsRemoved: none, attachmentsFailed: refused,
                        false, false, false, null, false, null, null);
                default:
                    return null;
            }
        }
    }

    private static ComDraftInfo Snapshot() => new ComDraftInfo(
        DraftId, "Work", "store-work", "Drafts", "folder-drafts", "A subject", "alice@example.com", null, null,
        Array.Empty<ComRecipientInfo>());

    // ---------------------------------------------------------------- fakes (public: the product binds them dynamically)

    /// <summary>A draft, as far as its attachments go.</summary>
    public sealed class FakeMail
    {
        public FakeMail(params string[] files)
        {
            Attachments = new FakeAttachments(files);
        }

        public FakeAttachments Attachments { get; }
    }

    /// <summary><c>Attachments</c>: counts from 1, puts a new file last, and refuses <see cref="Refused"/>.</summary>
    public sealed class FakeAttachments
    {
        private readonly List<FakeAttachment> _all = new List<FakeAttachment>();

        public FakeAttachments(string[] files)
        {
            _all.AddRange(files.Select(f => new FakeAttachment(_all, f, " (old)")));
        }

        public int Count => _all.Count;

        /// <summary>What the draft holds, the files it started with marked as old.</summary>
        internal IEnumerable<string> Files => _all.Select(a => a.FileName + a.Age);

        public object this[int index] => _all[index - 1];

        public object Add(string path)
        {
            FakeAttachment added = new FakeAttachment(_all, Path.GetFileName(path), string.Empty);
            if (added.FileName == Refused)
            {
                throw new COMException("Cannot add the attachment.", unchecked((int)0x80004005));
            }

            _all.Add(added);
            return added;
        }
    }

    /// <summary>One file of a draft.</summary>
    public sealed class FakeAttachment
    {
        private readonly List<FakeAttachment> _all;

        internal FakeAttachment(List<FakeAttachment> all, string fileName, string age)
        {
            _all = all;
            FileName = fileName;
            Age = age;
        }

        public string FileName { get; }

        internal string Age { get; }

        public void Delete() => _all.Remove(this);
    }
}
