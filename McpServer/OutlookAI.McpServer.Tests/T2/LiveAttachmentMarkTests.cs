using Microsoft.Win32;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mark of the web on a file saved from a mail - the NTFS stream <c>Zone.Identifier</c>, by which Office opens a file
/// protected: what Outlook's object model leaves on it, what save_attachment does, and what Outlook's own Save As does,
/// for a mail from an outside address, one the hub sent itself and one made here and never sent.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveAttachmentMarkTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveAttachmentMarkTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private string Tag => "OutlookAI-McpTest-mark-" + Marker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void TheMarkOfTheWeb_OnAFileSavedFromAMail()
    {
        string files = Path.Combine(Path.GetTempPath(), Tag);
        string word = "mark-" + Marker + ".docx";
        string text = "mark-" + Marker + ".txt";
        Directory.CreateDirectory(files);
        foreach (string name in new[] { word, text })
        {
            File.WriteAllText(Path.Combine(files, name), "Mark of the web probe.");
        }

        _output.WriteLine("disk: " + new DriveInfo(files[..1]).DriveFormat + "; policy SaveZoneInformation: user "
            + Policy(Registry.CurrentUser) + ", machine " + Policy(Registry.LocalMachine));
        try
        {
            string outside = _fixture.TaggedSubject("mark outside");
            Assert.NotNull(_fixture.Settings.MailSink);
            DateTime handed = DateTime.UtcNow;
            SinkInjector.Submit(_fixture.Settings.MailSink!, Hub, Marker, new[]
            {
                new WireMail("outside", outside)
                {
                    Text = "Mark of the web probe.",
                    Attachments = new[] { (word, "Mark of the web probe."), (text, "Mark of the web probe.") },
                    AttachedMail = new WireMail("attached", _fixture.TaggedSubject("mark attached mail")) { Text = "The attached mail." },
                },
            });
            LiveOutlookTestMailer.RequestDelivery();
            Look("outside", LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, outside, handed).EntryId, files, word);

            string own = _fixture.TaggedSubject("mark own");
            DateTime sent = LiveOutlookTestMailer.SendSelfMailWithAttachments(
                Hub, own, "Mark of the web probe.", new[] { Path.Combine(files, word), Path.Combine(files, text) });
            Look("sent to itself", LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, own, sent).EntryId, files, word);

            string draft = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
                Hub, _fixture.TaggedSubject("mark draft"), "Mark of the web probe.", new[] { Path.Combine(files, word), Path.Combine(files, text) });
            Look("draft", draft, files, word);
        }
        finally
        {
            ScratchFiles.TryDeleteTree(Path.Combine(AttachmentFileWriter.DownloadFolder, Tag));
            ScratchFiles.TryDeleteTree(files);
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
    }

    private void Look(string mail, string entryId, string files, string shownFile)
    {
        foreach (AttachmentView attachment in Service.Read(entryId, maxBodyChars: 0).Attachments)
        {
            SaveAttachmentOutcome saved = Service.SaveAttachment(entryId, attachment.Index, Tag);
            _output.WriteLine($"{mail}, save_attachment: {attachment.Index} '{attachment.FileName}' as '{saved.FileName}', {saved.SizeBytes} bytes, mark {Mark(saved.SavedPath)}");
        }

        Service.OpenInOutlook(entryId);
        try
        {
            IntPtr window = IntPtr.Zero;
            Assert.Equal(1, LiveOutlookTestMailer.WorkInTaggedWindows(Hub, Marker, (_, item, handle) =>
            {
                window = handle;
                object? attachments = null;
                object? first = null;
                try
                {
                    attachments = ((dynamic)item).Attachments;
                    first = ((dynamic)attachments!)[1];
                    string path = Path.Combine(files, mail + "-object-model.docx");
                    ((dynamic)first!).SaveAsFile(path);
                    _output.WriteLine($"{mail}, SaveAsFile to a new name: mark {Mark(path)}");
                }
                finally
                {
                    LiveOutlookTestMailer.Release(first);
                    LiveOutlookTestMailer.Release(attachments);
                }
            }));

            Thread.Sleep(3000);
            string byHand = Path.Combine(files, mail + "-by-hand.docx");
            bool there = OutlookSaveAs.Save(window, shownFile, byHand, _output.WriteLine);
            _output.WriteLine($"{mail}, Outlook's own Save As: " + (there ? "mark " + Mark(byHand) : "NOT SEEN"));
            if (!there)
            {
                try
                {
                    _output.WriteLine("screen: " + ScreenCapture.CaptureOutlookWindowByCaptionFragment(Marker, _fixture.ScreenshotsDirectory, "mark-" + mail.Replace(' ', '-') + ".png"));
                }
                catch (ScreenCaptureSkippedException skipped)
                {
                    _output.WriteLine("screen: " + skipped.Message);
                }
            }
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, entryId, Marker);
        }
    }

    /// <summary>What the stream Zone.Identifier of a file holds, on one line; "none" when the file has none.</summary>
    private static string Mark(string path)
    {
        try
        {
            return "'" + File.ReadAllText(path + ":Zone.Identifier").Trim().ReplaceLineEndings(" | ") + "'";
        }
        catch (FileNotFoundException)
        {
            return "none";
        }
    }

    private static object Policy(RegistryKey hive) =>
        Registry.GetValue(hive.Name + @"\Software\Microsoft\Windows\CurrentVersion\Policies\Attachments", "SaveZoneInformation", null) ?? "not set";
}
