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

    /// <summary>
    /// A file goes by the place the plan saw it at and by its name there. What is at that place by now with another name, or gives
    /// none, is not the file that was meant; and one that Outlook does not let go stays, and is not said to be gone.
    /// </summary>
    [Fact]
    public void AFileThatIsNotTheOneMeantAnyMore_OrThatOutlookKeeps_Stays()
    {
        string[] before = { "a.pdf", "b.pdf", "c.pdf", "a.pdf" };
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(before, before, Array.Empty<string>(), new[] { "a.pdf", "b.pdf", "c.pdf" });
        Assert.Equal(new[] { 1, 4 }, plan.Removals.Single(r => r.FileName == "a.pdf").Positions);

        FakeMail draft = new FakeMail("a.pdf", "other.pdf", "c.pdf", "a.pdf");
        draft.Attachments[3].Keeps = true;
        draft.Attachments[4].GivesNoName = true;
        (_, _, List<string> removed) = OutlookComSession.ApplyAttachments(draft, plan);

        Assert.Equal(new[] { "a.pdf" }, removed);
        Assert.Equal(3, draft.Attachments.Count);
        Assert.Equal("other.pdf", draft.Attachments[1].FileName);
    }

    /// <summary>
    /// By its name alone nobody could tell which of the two is on the draft, and a repeat that counts the names would leave out the
    /// one that is missing.
    /// </summary>
    [Fact]
    public void AfterAFileThatOutlookRefuses_NoOtherOfThatNameIsTried_AndBothAreNamed()
    {
        FakeMail draft = new FakeMail();
        draft.Attachments.RefusesOnce = true;
        DraftAttachmentWork plan = DraftAttachmentPlan.Build(
            Array.Empty<string>(), Array.Empty<string>(), new[] { @"C:\x\report.pdf", @"C:\y\Report.pdf", @"C:\x\terms.txt" }, Array.Empty<string>());

        (List<string> added, List<string> failed, _) = OutlookComSession.ApplyAttachments(draft, plan);

        Assert.Equal(new[] { "terms.txt" }, added);
        Assert.Equal(new[] { "report.pdf", "Report.pdf" }, failed);
        Assert.Equal(new[] { "terms.txt" }, draft.Attachments.Files);
    }

    /// <summary>Outlook can refuse to take a file off. Then the draft still has it, whatever else went well.</summary>
    [Fact]
    public void AFileThatOutlookDidNotTakeOff_IsNamedAsKept()
    {
        using MailService service = new MailService(DirectGateway.WithoutOutlook());
        ComAttachmentInfo[] there = { new(1, "Report.pdf", 64), new(2, "terms.txt", 64), new(3, "new.pdf", 64) };
        UpdateDraftOutcome Told(string[] added, string[] removed, params string[] asked) => service.ToUpdateOutcome(
            new ComDraftUpdateResult(
                Snapshot(), [], [], there, added, removed, attachmentsFailed: [], false, false, false, null, false, null, null),
            hitId: null, body: null, [], [], asked, resumed: false);

        UpdateDraftOutcome told = Told([], [], Refused, "gone.pdf");
        Assert.Equal(new[] { Refused }, told.AttachmentsKept);
        Assert.Equal(new[] { "gone.pdf" }, told.AttachmentsNotFound);

        // Two of the name, of which one went; and a file that took the place of the one that went.
        told = Told([], [Refused], Refused);
        Assert.Equal((Refused, null), (Assert.Single(told.AttachmentsKept!), told.AttachmentsNotFound));
        told = Told(["new.pdf"], ["new.pdf"], "new.pdf");
        Assert.Equal((null, null), (told.AttachmentsKept, told.AttachmentsNotFound));
    }

    /// <summary>
    /// The list is cut for a draft with very many files, and the number and the weight are of all of them. A file that Outlook
    /// refused lends its size to no other of its name.
    /// </summary>
    [Fact]
    public void AListOfFilesThatIsCut_SaysSo_AndCountsThemAll()
    {
        using MailService service = new MailService(DirectGateway.WithoutOutlook());
        ComAttachmentInfo[] many = Enumerable.Range(1, MailService.AttachmentsCap + 5).Select(i => new ComAttachmentInfo(i, "f" + i + ".txt", 10)).ToArray();
        DraftOutcomeBase Made(ComAttachmentInfo[] there) => service.ToDraftOutcome(
            "new", new ComDraftCreateResult(Snapshot(), true, false, false, "Drafts", false, attachments: there), null, null, ComDraftBody.FromText("body"), [], []);
        DraftOutcomeBase Updated(ComAttachmentInfo[] there, string[] failed, params DraftAttachmentFile[] files) => service.ToUpdateOutcome(
            new ComDraftUpdateResult(Snapshot(), [], [], there, [], [], failed, false, false, false, null, false, null, null), null, null, [], files, [], false);

        foreach (DraftOutcomeBase told in new[] { Made(many), Updated(many, []) })
        {
            Assert.Equal(MailService.AttachmentsCap, told.Attachments!.Count);
            Assert.Equal((true, many.Length, 10L * many.Length), (told.AttachmentsTruncated, told.AttachmentsTotal, told.AttachmentsTotalBytes));
        }

        foreach (DraftOutcomeBase told in new[] { Made(many[..2]), Updated(many[..2], []) })
        {
            Assert.Equal((null, null, 20L), (told.AttachmentsTruncated, told.AttachmentsTotal, told.AttachmentsTotalBytes));
        }

        DraftAttachmentFile refused = new(@"C:\x\report.pdf", "report.pdf", 7);
        ComAttachmentInfo[] old = { new(1, "Report.pdf", 64) };
        Assert.Equal(64, Assert.Single(Updated(old, [Refused], refused).Attachments!).SizeBytes);
        Assert.Equal(7, Assert.Single(Updated(old, [], refused).Attachments!).SizeBytes);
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
                    args![^1] = true;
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

        /// <summary>Whether it refuses <see cref="Refused"/> the first time only, as with a file another program had open.</summary>
        internal bool RefusesOnce { get; set; }

        private int _refusals;

        /// <summary>What the draft holds, the files it started with marked as old.</summary>
        internal IEnumerable<string> Files => _all.Select(a => a.FileName + a.Age);

        public FakeAttachment this[int index] => _all[index - 1];

        public object Add(string path)
        {
            FakeAttachment added = new FakeAttachment(_all, Path.GetFileName(path), string.Empty);
            if (string.Equals(added.FileName, Refused, StringComparison.OrdinalIgnoreCase) && (!RefusesOnce || _refusals++ == 0))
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
            _fileName = fileName;
            Age = age;
        }

        private readonly string _fileName;

        public string FileName => GivesNoName ? throw FakeOutlookItem.Refusal() : _fileName;

        /// <summary>Whether Outlook does not say what it is called.</summary>
        internal bool GivesNoName { get; set; }

        /// <summary>Whether Outlook does not take it off.</summary>
        internal bool Keeps { get; set; }

        internal string Age { get; }

        public void Delete()
        {
            if (Keeps)
            {
                throw FakeOutlookItem.Refusal();
            }

            _ = _all.Remove(this);
        }
    }
}
