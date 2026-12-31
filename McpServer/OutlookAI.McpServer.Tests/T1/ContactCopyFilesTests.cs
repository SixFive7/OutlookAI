// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The files of a contact's copy: where they may go, and that none is written over (RiskyCalls.targets).</summary>
public sealed class ContactCopyFilesTests
{
    /// <summary>A folder of a run no other test has.</summary>
    internal static string NewRun()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - these tests would write into the real folder");
        return ContactCopyFolder.OfRun("T1-" + Guid.NewGuid().ToString("N"));
    }

    /// <summary>An item or an attachment as the copy asks Outlook to save it, without Outlook. Public, because the calls bind late.</summary>
    public sealed class Saved
    {
        /// <summary>What it writes into the file.</summary>
        public string Content { get; init; } = "contact";

        /// <summary>The attachment's name.</summary>
        public string? FileName { get; init; }

        /// <summary>The kind of file the item was asked for.</summary>
        public int Type { get; private set; }

        /// <summary>Saves the item.</summary>
        public void SaveAs(string path, int type)
        {
            Type = type;
            File.WriteAllText(path, Content);
        }

        /// <summary>Saves the attachment.</summary>
        public void SaveAsFile(string path) => File.WriteAllText(path, Content);
    }

    [Fact]
    public void ACopy_IsTheContactItsNotesAndItsPicture_UnderOneName()
    {
        string run = NewRun();
        Saved contact = new();
        ComContactCopy whole = ContactCopyFiles.Save(contact, new byte[] { 1, 2 }, new Saved { Content = "picture", FileName = "Jane.PNG" }, run, "0001");

        Assert.Equal((run + @"\0001.msg", run + @"\0001.rtf", run + @"\0001.png"), (whole.MessageFile, whole.NotesFile, whole.PhotoFile));
        Assert.Equal(("contact", "picture", 9), (File.ReadAllText(whole.MessageFile), File.ReadAllText(whole.PhotoFile!), contact.Type));
        Assert.Equal(new byte[] { 1, 2 }, ContactCopyFiles.ReadNotes(whole.NotesFile!));

        // A picture without an ending Outlook would take back gets the one of what Outlook makes of every picture.
        ComContactCopy other = ContactCopyFiles.Save(new Saved(), null, new Saved { FileName = @"..\picture.exe" }, run, "0002");
        Assert.Equal((run + @"\0002.msg", null, run + @"\0002.jpg"), (other.MessageFile, other.NotesFile, other.PhotoFile));
    }

    [Fact]
    public void AFileThatIsThere_IsNeverWrittenOver()
    {
        string run = NewRun();
        ContactCopyFiles.Save(new Saved(), null, null, run, "0001");
        Assert.Throws<IOException>(() => ContactCopyFiles.Save(new Saved { Content = "other" }, null, null, run, "0001"));
        Assert.Equal("contact", File.ReadAllText(run + @"\0001.msg"));

        File.WriteAllText(run + @"\0002.rtf", "notes");
        Assert.Throws<IOException>(() => ContactCopyFiles.Save(new Saved(), new byte[] { 1 }, null, run, "0002"));
        Assert.Equal("notes", File.ReadAllText(run + @"\0002.rtf"));

        File.WriteAllText(run + @"\0003.jpg", "picture");
        Assert.Throws<IOException>(() => ContactCopyFiles.Save(new Saved(), null, new Saved { FileName = "a.jpg" }, run, "0003"));
        Assert.Equal("picture", File.ReadAllText(run + @"\0003.jpg"));
    }

    [Fact]
    public void AnyOtherPlace_IsRefused_AndNothingIsMadeThere()
    {
        string run = NewRun();
        string beside = Path.Combine(AuditLog.EffectiveDirectory, "T1-" + Guid.NewGuid().ToString("N"));
        foreach ((string directory, string name) in new[]
        {
            (beside, "0001"), (ContactCopyFolder.Root, "0001"), (run + @"\deeper", "0001"), (run, @"..\0001"), (run, "a.b"), (run, "con"), (run, string.Empty),
        })
        {
            Assert.Throws<ArgumentException>(() => ContactCopyFiles.Save(new Saved(), null, null, directory, name));
        }

        Assert.False(Directory.Exists(run));
        Assert.False(Directory.Exists(beside));
        foreach (string path in new[] { run + @"\0001.msg", run + @"\0001.txt", beside + @"\0001.rtf", run + @"\..\0001.rtf", "0001.rtf", ".rtf" })
        {
            Assert.Throws<ArgumentException>(() => ContactCopyFiles.ReadNotes(path));
        }
    }
}
