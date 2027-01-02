// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// manage_signature: validation, the formats a create writes and derives, the backup that comes before every change, editing in
/// place that touches only what was asked (each format, its encoding and its pictures), defaults set and cleared on their own
/// for the profile and account that the call names, and the refusals under a policy and while signatures may roam. Everything
/// runs in temp folders of the test against fake registries: the real Signatures folder and registry are never touched.
/// </summary>
public sealed class SignatureManagerTests : IDisposable
{
    private const string Profile = "Outlook";

    private readonly TempSignatureFolder _folder = new TempSignatureFolder();

    public void Dispose() => _folder.Dispose();

    private string Dir => _folder.Directory;

    private ManageSignatureOutcome Manage(
        ManageSignatureRequest request,
        FakeDefaultsStore? store = null,
        Func<DateTime>? utcNow = null,
        FakeSignatureSettings? settings = null)
    {
        return SignatureManager.Manage(request, Dir, _folder.BackupRoot, (store ?? new FakeDefaultsStore()).With(settings ?? new FakeSignatureSettings()), utcNow);
    }

    // ------------------------------------------------------------------ create + derivation

    [Fact]
    public void Create_FromTextOnly_WritesAllThreeRenditions_WithTheDocumentedEncodings()
    {
        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "My Sig",
            BodyText = "Met vriendelijke groet,\r\nJan Modaal - Café",
        });

        Assert.Equal("create", outcome.Action);
        Assert.Null(outcome.BackupPath);
        Assert.Equal(new[] { "html", "rtf", "text" }, outcome.FormatsWritten);
        Assert.Equal(new[] { "html", "rtf" }, outcome.FormatsDerived);

        byte[] htmBytes = File.ReadAllBytes(Path.Combine(Dir, "My Sig.htm"));
        Assert.False(htmBytes.Length >= 3 && htmBytes[0] == 0xEF && htmBytes[1] == 0xBB && htmBytes[2] == 0xBF,
            ".htm must not carry a UTF-8 BOM");
        string html = Encoding.UTF8.GetString(htmBytes);
        Assert.Contains("charset=utf-8", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Caf&#233;", html, StringComparison.Ordinal);

        byte[] txtBytes = File.ReadAllBytes(Path.Combine(Dir, "My Sig.txt"));
        Assert.True(txtBytes.Length >= 2 && txtBytes[0] == 0xFF && txtBytes[1] == 0xFE, ".txt must be UTF-16 LE with BOM");

        string rtf = File.ReadAllText(Path.Combine(Dir, "My Sig.rtf"));
        Assert.StartsWith(@"{\rtf1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\'e9", rtf, StringComparison.Ordinal); // é, in the code page the document names
        Assert.Contains(@"\par", rtf, StringComparison.Ordinal);
        Assert.True(File.ReadAllBytes(Path.Combine(Dir, "My Sig.rtf")).All(b => b < 0x80), ".rtf must be 7-bit");
    }

    [Fact]
    public void Create_FromHtmlOnly_DerivesTheTextAndAnRtfWithTheFormatting()
    {
        Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "HtmlOnly",
            BodyHtml = "<p>Kind regards,</p><p><b>Derived</b> Person</p>",
        });

        string text = File.ReadAllText(Path.Combine(Dir, "HtmlOnly.txt"));
        Assert.Contains("Kind regards,", text, StringComparison.Ordinal);
        Assert.Contains("Derived Person", text, StringComparison.Ordinal);
        Assert.DoesNotContain("<p>", text, StringComparison.Ordinal);

        string rtf = File.ReadAllText(Path.Combine(Dir, "HtmlOnly.rtf"));
        Assert.Contains(@"{\b Derived}", rtf, StringComparison.Ordinal);
        Assert.Contains("Person", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void Create_WithAPicture_PutsItInThePictureFolder_AndEmbedsItInTheDerivedRtf()
    {
        byte[] logo = TestPictures.Png(40, 20);
        string source = _folder.Outside("logo.png", logo);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "With Logo",
            BodyHtml = "<p>Jan</p><p><img src=\"With%20Logo_files/logo.png\" width=\"40\" height=\"20\"></p>",
            Pictures = new[] { new SignaturePictureChange { File = "logo.png", Path = source } },
        });

        Assert.Equal(new[] { "logo.png" }, outcome.PicturesAdded);
        Assert.Equal(logo, File.ReadAllBytes(Path.Combine(Dir, "With Logo_files", "logo.png")));
        string rtf = File.ReadAllText(Path.Combine(Dir, "With Logo.rtf"));
        Assert.Contains(@"\pngblip", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\picwgoal600", rtf, StringComparison.Ordinal); // 40 px at 15 twips a pixel
        Assert.Single(SignatureRtf.FindPictures(rtf));
        Assert.Equal(Convert.ToHexString(SHA256.HashData(logo)), SignatureRtf.FindPictures(rtf)[0].Sha256);
    }

    [Fact]
    public void Create_TheHtmlMayNotPointAtAPictureThatWillNotExist()
    {
        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Broken",
            BodyHtml = "<p><img src=\"Broken_files/missing.png\"></p>",
        }));
        Assert.Contains("missing.png", refusal.Message, StringComparison.Ordinal);

        ArgumentException stray = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Stray",
            BodyHtml = "<p><img src=\"logo.png\"></p>",
        }));
        Assert.Contains("Stray_files/<file>", stray.Message, StringComparison.Ordinal);
        Assert.Empty(Directory.GetFileSystemEntries(Dir));
    }

    [Fact]
    public void Create_FullHtmlDocument_IsWrittenAsIs_FragmentGetsWrapped()
    {
        string fullDoc = "<html><head><meta charset=\"utf-8\"></head><body><p>Doc</p></body></html>";
        Manage(new ManageSignatureRequest { Action = "create", Name = "FullDoc", BodyHtml = fullDoc });
        Assert.Equal(fullDoc, File.ReadAllText(Path.Combine(Dir, "FullDoc.htm")));

        Manage(new ManageSignatureRequest { Action = "create", Name = "Fragment", BodyHtml = "<p>Frag</p>" });
        string wrapped = File.ReadAllText(Path.Combine(Dir, "Fragment.htm"));
        Assert.Contains("<html>", wrapped, StringComparison.Ordinal);
        Assert.Contains("charset=utf-8", wrapped, StringComparison.Ordinal);
        Assert.Contains("<p>Frag</p>", wrapped, StringComparison.Ordinal);
    }

    [Fact]
    public void Create_ExistingName_IsRejected_PointingAtUpdate()
    {
        File.WriteAllText(Path.Combine(Dir, "Taken.htm"), "<p>x</p>");

        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            Manage(new ManageSignatureRequest { Action = "create", Name = "Taken", BodyText = "x" }));
        Assert.Contains("update", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void TheReservedWordNone_IsNeverASignatureName()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            Manage(new ManageSignatureRequest { Action = "create", Name = "None", BodyText = "x" }));
        Assert.Contains("reserved", ex.Message, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the backup

    [Fact]
    public void BackupPath_HasTheDocumentedShape_UtcTimestampDashName()
    {
        SeedSignature("Shaped", withResources: false);
        DateTime fixedUtc = new DateTime(2026, 7, 25, 3, 4, 5, 678, DateTimeKind.Utc);

        ManageSignatureOutcome outcome = Manage(
            new ManageSignatureRequest { Action = "update", Name = "Shaped", BodyHtml = "<p>new</p>", BodyText = "new" },
            utcNow: () => fixedUtc);

        Assert.Equal(Path.Combine(_folder.BackupRoot, "20260725T030405678Z-Shaped"), outcome.BackupPath);
        Assert.True(Directory.Exists(outcome.BackupPath!));
    }

    [Fact]
    public void Update_SendingEveryRendition_BacksUpThePreviousFileSet_ByteIdentical_AndKeepsThePictures()
    {
        // An update must keep the picture folder, and must not make the .rtf anew from plain text.
        byte[] resourceBytes = { 1, 2, 3, 4, 5 };
        SeedSignature("Rich", withResources: true, resourceBytes);
        File.WriteAllText(Path.Combine(Dir, "Rich.rtf"), @"{\rtf1\ansi Old {\b rich} text}");
        byte[] htmBefore = File.ReadAllBytes(Path.Combine(Dir, "Rich.htm"));

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Rich",
            BodyHtml = "<html><body><p>Replaced <b>html</b></p><p><img src=\"Rich_files/img.png\"></p></body></html>",
            BodyRtf = @"{\rtf1\ansi Replaced {\b rtf}}",
            BodyText = "Replaced content",
        });

        Assert.NotNull(outcome.BackupPath);
        Assert.Equal(htmBefore, File.ReadAllBytes(Path.Combine(outcome.BackupPath!, "Rich.htm")));
        Assert.Equal("old text", File.ReadAllText(Path.Combine(outcome.BackupPath!, "Rich.txt")));
        Assert.Equal(@"{\rtf1\ansi Old {\b rich} text}", File.ReadAllText(Path.Combine(outcome.BackupPath!, "Rich.rtf")));
        Assert.Equal(resourceBytes, File.ReadAllBytes(Path.Combine(outcome.BackupPath!, "Rich_files", "img.png")));

        // Each format is the one sent, none made from another, and the pictures stay.
        Assert.Equal(new[] { "html", "rtf", "text" }, outcome.FormatsWritten);
        Assert.Null(outcome.Advice);
        Assert.Equal("Replaced content", File.ReadAllText(Path.Combine(Dir, "Rich.txt")));
        Assert.Contains("Replaced <b>html</b>", File.ReadAllText(Path.Combine(Dir, "Rich.htm")), StringComparison.Ordinal);
        Assert.Equal(@"{\rtf1\ansi Replaced {\b rtf}}", File.ReadAllText(Path.Combine(Dir, "Rich.rtf")));
        Assert.Equal(resourceBytes, File.ReadAllBytes(Path.Combine(Dir, "Rich_files", "img.png")));
    }

    [Theory]
    [InlineData(true, false, false, "body_rtf and body_text")]
    [InlineData(false, true, false, "body_html and body_text")]
    [InlineData(false, false, true, "body_html and body_rtf")]
    [InlineData(true, true, false, "body_text")]
    [InlineData(true, false, true, "body_rtf")]
    [InlineData(false, true, true, "body_html")]
    public void Update_ThatLeavesOutAFormatTheSignatureHas_IsRefused_NamingIt_NothingWritten(
        bool sendHtml, bool sendRtf, bool sendText, string missing)
    {
        // An update sends every format the signature has: nothing is converted from one to another.
        SeedSignature("Three", withResources: false);
        File.WriteAllText(Path.Combine(Dir, "Three.rtf"), @"{\rtf1\ansi old rtf}");
        Dictionary<string, byte[]> before = Snapshot("Three");

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Three",
            BodyHtml = sendHtml ? "<p>new</p>" : null,
            BodyRtf = sendRtf ? @"{\rtf1\ansi new}" : null,
            BodyText = sendText ? "new" : null,
        }));

        Assert.Contains("'Three' has an HTML, an RTF and a plain-text rendition", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Missing: " + missing + ".", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("list_signatures(name)", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was written", refusal.Message, StringComparison.Ordinal);
        Assert.Equal(before.Keys.OrderBy(k => k), Snapshot("Three").Keys.OrderBy(k => k));
        Assert.All(before, file => Assert.Equal(file.Value, File.ReadAllBytes(file.Key)));
        Assert.False(Directory.Exists(_folder.BackupRoot), "a refusal comes before the backup");
    }

    [Fact]
    public void Update_OfASignatureWithFewerFormats_NeedsOnlyThoseItHas_AndMayAddOne()
    {
        // A signature without an RTF file needs no body_rtf, and may be given one, which adds it.
        SeedSignature("Two", withResources: false);

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Two",
            BodyRtf = @"{\rtf1\ansi only rtf}",
        }));
        Assert.Contains("'Two' has an HTML and a plain-text rendition", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Missing: body_html and body_text.", refusal.Message, StringComparison.Ordinal);

        ManageSignatureOutcome both = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Two",
            BodyHtml = "<p>new html</p>",
            BodyText = "new text",
        });
        Assert.Equal(new[] { "html", "text" }, both.FormatsWritten);
        Assert.False(File.Exists(Path.Combine(Dir, "Two.rtf")), "nothing is derived: no RTF appears unasked");

        ManageSignatureOutcome added = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Two",
            BodyHtml = "<p>newer html</p>",
            BodyRtf = @"{\rtf1\ansi newer rtf}",
            BodyText = "newer text",
        });
        Assert.Equal(new[] { "html", "rtf", "text" }, added.FormatsWritten);
        Assert.Equal(@"{\rtf1\ansi newer rtf}", File.ReadAllText(Path.Combine(Dir, "Two.rtf")));
    }

    [Fact]
    public void Update_ThatSendsNoRendition_IsNotAskedForTheOthers()
    {
        // replace edits every format that has the text, and pictures touch only the picture folder: neither sends a format
        // whole, so neither needs the others.
        SeedSignature("Edits", withResources: true);
        File.WriteAllText(Path.Combine(Dir, "Edits.rtf"), @"{\rtf1\ansi old text}");

        ManageSignatureOutcome replaced = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Edits",
            Replace = new[] { new SignatureTextEdit { Find = "old", Replace = "new" } },
        });
        Assert.Equal(new[] { "html", "rtf", "text" }, replaced.FormatsWritten);

        ManageSignatureOutcome pictures = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Edits",
            Pictures = new[] { new SignaturePictureChange { File = "extra.png", Path = _folder.Outside("extra.png", TestPictures.Png(2, 2)) } },
        });
        Assert.Equal(new[] { "extra.png" }, pictures.PicturesAdded);
    }

    [Fact]
    public void Update_Replace_EditsEveryRenditionInPlace_KeepingEachOnesEncoding()
    {
        // As Word writes them: windows-1252 HTML with a charset meta and a line wrap inside the
        // text, RTF with \'xx escapes and a picture, a UTF-16 text file.
        Encoding w1252 = SignatureText.CodePage(1252);
        string html = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"></head>"
            + "<body><p class=MsoNormal>Jan Modaal &#8211; Café de\r\nBuren</p><p>Tel 010 123</p></body></html>";
        _folder.Write("Word.htm", html, w1252);
        byte[] png = TestPictures.Png(2, 2);
        string rtf = @"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0 Calibri;}}\f0 Jan Modaal - Caf\'e9 de Buren\par Tel 010 123\par "
            + @"{\*\shppict{\pict\pngblip " + TestPictures.Hex(png) + "}}}";
        _folder.Write("Word.rtf", rtf, Encoding.ASCII);
        _folder.Write("Word.txt", "Jan Modaal - Café de Buren\r\nTel 010 123\r\n", Encoding.Unicode);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Word",
            Replace = new[]
            {
                new SignatureTextEdit { Find = "Café de Buren", Replace = "Café De Gouden Leeuw" },
                new SignatureTextEdit { Find = "Tel 010 123", Replace = "Tel 010 999" },
            },
        });

        SignatureReplacementView cafe = outcome.Replacements![0];
        Assert.Equal(1, cafe.Html);
        Assert.Equal(1, cafe.Rtf);
        Assert.Equal(1, cafe.Text);
        Assert.Equal(new[] { "html", "rtf", "text" }, outcome.FormatsWritten);

        // HTML: still windows-1252, markup untouched, the text replaced where Word wrapped it.
        byte[] htmlAfter = File.ReadAllBytes(Path.Combine(Dir, "Word.htm"));
        string decoded = w1252.GetString(htmlAfter);
        Assert.Contains("Café De Gouden Leeuw", decoded, StringComparison.Ordinal);
        Assert.Contains("Tel 010 999", decoded, StringComparison.Ordinal);
        Assert.Contains("<p class=MsoNormal>Jan Modaal &#8211; ", decoded, StringComparison.Ordinal);
        Assert.Contains("charset=windows-1252", decoded, StringComparison.Ordinal);
        Assert.Contains((byte)0xE9, htmlAfter);

        // RTF: replaced in its own escaping, the picture byte for byte.
        string rtfAfter = File.ReadAllText(Path.Combine(Dir, "Word.rtf"));
        Assert.Contains(@"Caf\'e9 De Gouden Leeuw", rtfAfter, StringComparison.Ordinal);
        Assert.Contains(TestPictures.Hex(png), rtfAfter, StringComparison.Ordinal);

        // Text: still UTF-16 with its mark.
        byte[] textAfter = File.ReadAllBytes(Path.Combine(Dir, "Word.txt"));
        Assert.True(textAfter[0] == 0xFF && textAfter[1] == 0xFE);
        Assert.Contains("Café De Gouden Leeuw", Encoding.Unicode.GetString(textAfter, 2, textAfter.Length - 2), StringComparison.Ordinal);
    }

    [Fact]
    public void Update_Replace_SplitByFormatting_IsRefused_NothingWritten()
    {
        _folder.Write("Split.htm", "<html><body><p>Jan <b>Modaal</b></p></body></html>", Encoding.ASCII);
        _folder.Write("Split.txt", "Jan Modaal", Encoding.ASCII);

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Split",
            Replace = new[] { new SignatureTextEdit { Find = "Jan Modaal", Replace = "J. Modaal" } },
        }));

        Assert.Contains("formatting", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("body_html", refusal.Message, StringComparison.Ordinal);
        Assert.Equal("Jan Modaal", File.ReadAllText(Path.Combine(Dir, "Split.txt")));
        Assert.False(Directory.Exists(_folder.BackupRoot), "a refusal comes before the backup");
    }

    [Fact]
    public void Update_Replace_NotFoundAnywhere_IsRefused()
    {
        SeedSignature("Plain", withResources: false);

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Plain",
            Replace = new[] { new SignatureTextEdit { Find = "Nowhere", Replace = "x" } },
        }));

        Assert.Contains("not found in any rendition", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Update_Pictures_AddReplaceRemove_KeepWordsFileListInStep()
    {
        _folder.Write("Logo.htm", "<html><body><p><img src=\"Logo_files/image001.png\"></p><p><img src=\"Logo_files/old.png\"></p></body></html>", Encoding.ASCII);
        byte[] oldLogo = TestPictures.Png(10, 10, 1);
        _folder.WriteBytes(Path.Combine("Logo_files", "image001.png"), oldLogo);
        _folder.WriteBytes(Path.Combine("Logo_files", "old.png"), TestPictures.Png(5, 5, 2));
        _folder.Write(Path.Combine("Logo_files", "filelist.xml"),
            "<xml xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n <o:MainFile HRef=\"../Logo.htm\"/>\r\n"
            + " <o:File HRef=\"image001.png\"/>\r\n <o:File HRef=\"old.png\"/>\r\n <o:File HRef=\"filelist.xml\"/>\r\n</xml>", Encoding.ASCII);
        byte[] newLogo = TestPictures.Png(10, 10, 3);
        byte[] banner = TestPictures.Jpeg(300, 50);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Logo",
            BodyHtml = "<html><body><p><img src=\"Logo_files/image001.png\"></p><p><img src=\"Logo_files/banner.jpg\"></p></body></html>",
            Pictures = new[]
            {
                new SignaturePictureChange { File = "image001.png", Path = _folder.Outside("new.png", newLogo) },
                new SignaturePictureChange { File = "banner.jpg", Path = _folder.Outside("banner.jpg", banner) },
                new SignaturePictureChange { File = "old.png", Remove = true },
            },
        });

        Assert.Equal(new[] { "banner.jpg" }, outcome.PicturesAdded);
        Assert.Equal(new[] { "image001.png" }, outcome.PicturesReplaced);
        Assert.Equal(new[] { "old.png" }, outcome.PicturesRemoved);
        Assert.Equal(newLogo, File.ReadAllBytes(Path.Combine(Dir, "Logo_files", "image001.png")));
        Assert.Equal(banner, File.ReadAllBytes(Path.Combine(Dir, "Logo_files", "banner.jpg")));
        Assert.False(File.Exists(Path.Combine(Dir, "Logo_files", "old.png")));
        string fileList = File.ReadAllText(Path.Combine(Dir, "Logo_files", "filelist.xml"));
        Assert.Contains("banner.jpg", fileList, StringComparison.Ordinal);
        Assert.DoesNotContain("old.png", fileList, StringComparison.Ordinal);
        Assert.Contains("image001.png", fileList, StringComparison.Ordinal);
        Assert.Equal(oldLogo, File.ReadAllBytes(Path.Combine(outcome.BackupPath!, "Logo_files", "image001.png")));
    }

    /// <summary>
    /// Word's list of the picture folder is XML: a file name with an ampersand goes in by its name there, and comes out again,
    /// as does a letter the list's own charset does not hold.
    /// </summary>
    [Theory]
    [InlineData("R&D.png")]
    [InlineData("Caf\u00e9's.png")]
    public void Update_APictureWithAnyName_GoesIntoWordsFileList_AndOutOfIt(string picture)
    {
        _folder.Write("Named.htm", "<html><body><p>Jan</p></body></html>", Encoding.ASCII);
        _folder.Write(Path.Combine("Named_files", "filelist.xml"),
            "<xml xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n <o:MainFile HRef=\"../Named.htm\"/>\r\n"
            + " <o:File HRef=\"O&amp;K.png\"/>\r\n <o:File HRef=\"filelist.xml\"/>\r\n</xml>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Named_files", "O&K.png"), TestPictures.Png(1, 1));

        Change(new SignaturePictureChange { File = picture, Path = _folder.Outside("new.png", TestPictures.Png(2, 2)) });
        Assert.Equal(new[] { "O&K.png", picture, "filelist.xml" }, Listed());

        Change(new SignaturePictureChange { File = picture, Remove = true }, new SignaturePictureChange { File = "O&K.png", Remove = true });
        Assert.Equal(new[] { "filelist.xml" }, Listed());

        void Change(params SignaturePictureChange[] pictures) => Manage(new ManageSignatureRequest { Action = "update", Name = "Named", Pictures = pictures });

        string[] Listed() => System.Xml.Linq.XDocument.Load(Path.Combine(Dir, "Named_files", "filelist.xml")).Root!.Elements()
            .Where(e => e.Name.LocalName == "File").Select(e => e.Attribute("HRef")!.Value).ToArray();
    }

    [Fact]
    public void Update_APictureTheHtmlStillShows_CannotBeRemoved_AndAPictureMustBeWhatItsNameSays()
    {
        _folder.Write("Shown.htm", "<html><body><img src=\"Shown_files/logo.png\"></body></html>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Shown_files", "logo.png"), TestPictures.Png(1, 1));

        ArgumentException shown = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Shown",
            Pictures = new[] { new SignaturePictureChange { File = "logo.png", Remove = true } },
        }));
        Assert.Contains("still shown", shown.Message, StringComparison.Ordinal);

        ArgumentException mislabelled = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Shown",
            Pictures = new[] { new SignaturePictureChange { File = "logo.png", Path = _folder.Outside("photo.jpg", TestPictures.Jpeg(4, 4)) } },
        }));
        Assert.Contains("not a PNG picture", mislabelled.Message, StringComparison.Ordinal);
        Assert.True(File.Exists(Path.Combine(Dir, "Shown_files", "logo.png")));
    }

    [Fact]
    public void Update_BodyRtf_KeepsEachTokensPictureByteForByte_AndEmbedsANewOne()
    {
        byte[] png = TestPictures.Png(3, 3, 7);
        string pictureGroup = @"{\*\shppict{\pict\picwgoal450\pichgoal450\pngblip" + "\r\n" + TestPictures.Hex(png) + "}}"
            + "\r\n" + @"{\nonshppict{\pict\wmetafile8 0102}}";
        string original = @"{\rtf1\ansi Old line\par " + pictureGroup + "}";
        _folder.Write("Tokens.rtf", original, Encoding.ASCII);
        _folder.Write("Tokens.txt", "Old line", Encoding.ASCII);
        string elided = SignatureRtf.Elide(original);
        Assert.Equal(@"{\rtf1\ansi Old line\par [[picture:1]]}", elided);
        byte[] fresh = TestPictures.Png(8, 4, 9);

        Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Tokens",
            BodyRtf = elided.Replace("Old line", "New line") .Replace("[[picture:1]]", "[[picture:1]][[picture-file:" + _folder.Outside("fresh.png", fresh) + "|16x8]]"),
            BodyText = "New line",
        });

        string after = File.ReadAllText(Path.Combine(Dir, "Tokens.rtf"));
        Assert.Contains("New line", after, StringComparison.Ordinal);
        Assert.Contains(pictureGroup, after, StringComparison.Ordinal);
        IReadOnlyList<RtfPicture> pictures = SignatureRtf.FindPictures(after);
        Assert.Equal(2, pictures.Count);
        Assert.Equal(Convert.ToHexString(SHA256.HashData(fresh)), pictures[1].Sha256);
        Assert.Equal(240, pictures[1].WidthTwips);

        ArgumentException unknown = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Tokens",
            BodyRtf = @"{\rtf1 [[picture:9]]}",
            BodyText = "New line",
        }));
        Assert.Contains("[[picture:9]]", unknown.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Delete_RemovesTheFileSet_AfterBackingItUp()
    {
        SeedSignature("Doomed", withResources: true, new byte[] { 9, 9 });

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest { Action = "delete", Name = "Doomed" });

        Assert.NotNull(outcome.BackupPath);
        Assert.NotNull(outcome.FilesDeleted);
        Assert.Equal(3, outcome.FilesDeleted!.Count); // .htm + .txt + _files
        Assert.False(File.Exists(Path.Combine(Dir, "Doomed.htm")));
        Assert.False(File.Exists(Path.Combine(Dir, "Doomed.txt")));
        Assert.False(Directory.Exists(Path.Combine(Dir, "Doomed_files")));
        Assert.True(File.Exists(Path.Combine(outcome.BackupPath!, "Doomed.htm")));
        Assert.Equal(new byte[] { 9, 9 }, File.ReadAllBytes(Path.Combine(outcome.BackupPath!, "Doomed_files", "img.png")));
    }

    [Fact]
    public void FailingBackup_AbortsTheOperation_NothingModified()
    {
        SeedSignature("Protected", withResources: false);

        Directory.CreateDirectory(Path.GetDirectoryName(_folder.BackupRoot)!);
        File.WriteAllText(_folder.BackupRoot, "not a directory");

        OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() =>
            Manage(new ManageSignatureRequest { Action = "delete", Name = "Protected" }));

        Assert.True(File.Exists(Path.Combine(Dir, "Protected.htm")), "a failed backup must leave the signature untouched");
        Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
        Assert.Contains("your signatures were not modified", failure.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("INCOMPLETE BACKUP", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ABackupThatFailedPartWay_NamesTheFolderItLeftBehind()
    {
        SeedSignature("Protected", withResources: false);

        string source = Path.Combine(Dir, "Protected.htm");
        using (File.Open(source, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            OperationOutcomeException failure = Assert.Throws<OperationOutcomeException>(() =>
                Manage(new ManageSignatureRequest { Action = "delete", Name = "Protected" }));

            Assert.Equal(MutationOutcome.Unchanged, failure.Outcome);
            Assert.Contains("INCOMPLETE BACKUP", failure.Message, StringComparison.Ordinal);
            Assert.Contains(_folder.BackupRoot, failure.Message, StringComparison.OrdinalIgnoreCase);
        }

        Assert.True(File.Exists(source), "a failed backup must leave the signature untouched");
    }

    [Fact]
    public void UpdateAndDelete_OfAMissingSignature_AreRejected()
    {
        ArgumentException update = Assert.Throws<ArgumentException>(() =>
            Manage(new ManageSignatureRequest { Action = "update", Name = "Ghost", BodyText = "x" }));
        Assert.Contains("not found", update.Message, StringComparison.OrdinalIgnoreCase);

        ArgumentException delete = Assert.Throws<ArgumentException>(() =>
            Manage(new ManageSignatureRequest { Action = "delete", Name = "Ghost" }));
        Assert.Contains("not found", delete.Message, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A picture folder alone, as a delete leaves one that had to stop, is no signature, and a delete clears it up.</summary>
    [Fact]
    public void APictureFolderAlone_IsNoSignature_AndCanStillBeDeleted()
    {
        _folder.WriteBytes(Path.Combine("Gone_files", "logo.png"), TestPictures.Png(1, 1));
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com");

        ArgumentException byDefault = Assert.Throws<ArgumentException>(() => Manage(SetDefault("Gone", Profile, "jan@example.com"), store));
        Assert.Contains("was not found", byDefault.Message, StringComparison.Ordinal);
        Assert.Empty(store.Writes);

        ArgumentException update = Assert.Throws<ArgumentException>(
            () => Manage(new ManageSignatureRequest { Action = "update", Name = "Gone", BodyText = "x" }, store));
        Assert.Contains("was not found", update.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(Path.Combine(Dir, "Gone.txt")));

        Manage(new ManageSignatureRequest { Action = "delete", Name = "Gone" }, store);
        Assert.False(Directory.Exists(Path.Combine(Dir, "Gone_files")));
    }

    // ------------------------------------------------------------------ a picture folder in another language

    /// <summary>
    /// Office names the folder in its own language, and a folder that is not called 'Name_files' has to be found too. Otherwise
    /// every edit is refused, a new logo goes into a folder the signature does not use, and a delete leaves the folder behind.
    /// </summary>
    [Theory]
    [InlineData("_bestanden")]
    [InlineData("-Dateien")]
    [InlineData("_fichiers")]
    [InlineData(".files")]
    public void ALogoOfAnOfficeInAnotherLanguage_IsListed_Changed_BackedUp_AndDeleted(string word)
    {
        string folder = "Mijn naam" + word;
        string reference = "Mijn%20naam" + word + "/";
        byte[] oldLogo = TestPictures.Png(10, 10, 1);
        byte[] newLogo = TestPictures.Png(10, 10, 2);
        _folder.Write("Mijn naam.htm", "<html><head><link rel=File-List href=\"" + reference + "filelist.xml\"></head>"
            + "<body><p>Tel 1</p><p><img src=\"" + reference + "image001.png\"></p></body></html>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine(folder, "image001.png"), oldLogo);
        _folder.Write(Path.Combine(folder, "filelist.xml"),
            "<xml xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n <o:MainFile HRef=\"../Mijn%20naam.htm\"/>\r\n"
            + " <o:File HRef=\"image001.png\"/>\r\n <o:File HRef=\"filelist.xml\"/>\r\n</xml>", Encoding.ASCII);

        SignatureInfo listed = Assert.Single(SignatureCatalog.ListSignatures(Dir));
        Assert.Equal(Path.Combine(Dir, folder), listed.ResourceDirectory);
        Assert.Equal(1, listed.PictureCount);

        ManageSignatureOutcome changed = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Mijn naam",
            Replace = new[] { new SignatureTextEdit { Find = "Tel 1", Replace = "Tel 2" } },
            Pictures = new[] { new SignaturePictureChange { File = "image001.png", Path = _folder.Outside("new.png", newLogo) } },
        });

        Assert.Equal(new[] { "image001.png" }, changed.PicturesReplaced);
        Assert.Null(changed.PicturesAdded);
        Assert.Equal(newLogo, File.ReadAllBytes(Path.Combine(Dir, folder, "image001.png")));
        Assert.Equal(oldLogo, File.ReadAllBytes(Path.Combine(changed.BackupPath!, folder, "image001.png")));
        Assert.False(Directory.Exists(Path.Combine(Dir, "Mijn naam_files")));

        ManageSignatureOutcome deleted = Manage(new ManageSignatureRequest { Action = "delete", Name = "Mijn naam" });

        Assert.Empty(Directory.GetFileSystemEntries(Dir));
        Assert.Equal(newLogo, File.ReadAllBytes(Path.Combine(deleted.BackupPath!, folder, "image001.png")));
    }

    [Fact]
    public void AReferenceThatWasThere_DoesNotRefuseAnEdit_OneTheCallAddsStillDoes()
    {
        // A signature copied by hand from another one: Outlook shows no logo, and that is no reason to refuse a telephone number.
        const string Html = "<html><body><p>Tel 1</p><img src=\"Oud_bestanden/image001.png\"><img src=\"Kopie_files/gone.png\"></body></html>";
        _folder.Write("Kopie.htm", Html, Encoding.ASCII);

        ManageSignatureOutcome edited = Manage(new ManageSignatureRequest
        {
            Action = "update", Name = "Kopie", Replace = new[] { new SignatureTextEdit { Find = "Tel 1", Replace = "Tel 2" } },
        });
        Assert.Equal(1, edited.Replacements![0].Html);

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update", Name = "Kopie", BodyHtml = Html.Replace("</body>", "<img src=\"elders/new.png\"></body>"),
        }));
        Assert.Contains("elders/new.png", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("image001.png", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("gone.png", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Delete_LeavesAFolderThatMayBeAnothers_AndSaysSo()
    {
        // 'Jan-werk_files' is a folder of 'Jan-werk'. 'Jan-logos' was made by hand, and nothing says whose it is.
        SeedSignature("Jan-werk", withResources: true);
        _folder.Write("Jan.htm", "<html><body><img src=\"Jan-logos/logo.png\"></body></html>", Encoding.ASCII);
        _folder.Write("Piet.htm", "<html><body><img src=\"Jan-logos/logo.png\"></body></html>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Jan-logos", "logo.png"), TestPictures.Png(1, 1));

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest { Action = "delete", Name = "Jan" });

        Assert.Equal(new[] { Path.Combine(Dir, "Jan.htm") }, outcome.FilesDeleted);
        Assert.True(File.Exists(Path.Combine(Dir, "Jan-logos", "logo.png")));
        Assert.True(File.Exists(Path.Combine(Dir, "Jan-werk_files", "img.png")));
        Assert.Contains("Jan-logos stays", outcome.Advice, StringComparison.Ordinal);
    }

    [Fact]
    public void APictureInAFolderMadeByHand_IsBackedUpBeforeItIsReplaced()
    {
        byte[] old = TestPictures.Png(1, 1, 1);
        _folder.Write("Jan.htm", "<html><body><img src=\"Jan-logos/logo.png\"></body></html>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Jan-logos", "logo.png"), old);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Jan",
            Pictures = new[] { new SignaturePictureChange { File = "logo.png", Path = _folder.Outside("new.png", TestPictures.Png(1, 1, 2)) } },
        });

        Assert.Equal(new[] { "logo.png" }, outcome.PicturesReplaced);
        Assert.Equal(old, File.ReadAllBytes(Path.Combine(outcome.BackupPath!, "Jan-logos", "logo.png")));
    }

    [Fact]
    public void Update_APictureTheHtmlDoesNotShow_IsNotReportedAsIfItWereSeen()
    {
        _folder.Write("Plain.htm", "<html><body><p>Jan</p></body></html>", Encoding.ASCII);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Plain",
            Pictures = new[] { new SignaturePictureChange { File = "logo.png", Path = _folder.Outside("logo.png", TestPictures.Png(1, 1)) } },
        });

        Assert.Equal(new[] { "logo.png" }, outcome.PicturesAdded);
        Assert.Contains("The HTML does not show logo.png", outcome.Advice, StringComparison.Ordinal);
        Assert.Contains("'Plain_files/<file>'", outcome.Advice, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("//host.invalid/logo.png")]
    [InlineData("\\\\host.invalid\\share\\logo.png")]
    public void AnAddressThatNamesOnlyAHost_IsRefused_AndNobodyIsAskedForIt(string address)
    {
        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create", Name = "Host", BodyHtml = "<p>Jan</p><img src=\"" + address + "\">",
        }));

        Assert.Contains("without https: or http:", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("computer of that name", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(Directory.GetFileSystemEntries(Dir));
    }

    /// <summary>
    /// The same for a picture that is named by its path, in every spelling Windows takes for another computer: as a picture of the
    /// signature, and as one in its RTF.
    /// </summary>
    [Theory]
    [InlineData("//host.example/share/logo.png", "is a web address without https: or http:, not a file")]
    [InlineData(@"\\host.example\share\logo.png", "is on 'host.example', a computer that Windows does not count among the user's own network")]
    [InlineData(@"/\host.example\share\logo.png", "is on 'host.example', a computer that Windows does not count among the user's own network")]
    [InlineData(@"\/host.example/share/logo.png", "is on 'host.example', a computer that Windows does not count among the user's own network")]
    [InlineData(@"\\?\UNC\host.example\share\logo.png", "is on 'host.example', a computer that Windows does not count among the user's own network")]
    [InlineData(@"\pictures\logo.png", "is not a full path")]
    public void APictureOnAnotherComputer_IsRefused_AndNobodyIsAskedForIt(string path, string why)
    {
        foreach (ManageSignatureRequest request in new[]
        {
            new ManageSignatureRequest
            {
                Action = "create", Name = "Host", BodyHtml = "<p>Jan</p>", Pictures = new[] { new SignaturePictureChange { File = "logo.png", Path = path } },
            },
            new ManageSignatureRequest { Action = "create", Name = "Host", BodyHtml = "<p>Jan</p>", BodyRtf = @"{\rtf1 Jan [[picture-file:" + path + "]]}" },
        })
        {
            ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(request));

            Assert.Contains("picture path '" + path + "' " + why, refusal.Message, StringComparison.Ordinal);
            Assert.Empty(Directory.GetFileSystemEntries(Dir));
        }
    }

    [Fact]
    public void Create_SaysWhichPicturesTheRtfMadeFromTheHtmlLeavesOut()
    {
        byte[] gif = Encoding.ASCII.GetBytes("GIF89a").Concat(new byte[] { 1, 0, 1, 0, 0, 0, 0 }).ToArray();

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Moving",
            BodyHtml = "<p>Jan</p><img src=\"Moving_files/logo.gif\"><img src=\"https://example.com/banner.png\"><img src=\"Moving_files/ok.png\">",
            Pictures = new[]
            {
                new SignaturePictureChange { File = "logo.gif", Path = _folder.Outside("logo.gif", gif) },
                new SignaturePictureChange { File = "ok.png", Path = _folder.Outside("ok.png", TestPictures.Png(2, 2)) },
            },
        });

        Assert.Contains("leaves out Moving_files/logo.gif, https://example.com/banner.png:", outcome.Advice, StringComparison.Ordinal);
        Assert.Single(SignatureRtf.FindPictures(File.ReadAllText(Path.Combine(Dir, "Moving.rtf"))));
    }

    // ------------------------------------------------------------------ replace: what it changed and what it did not

    [Fact]
    public void Replace_TakesAnyWhiteSpaceForAnyOther_InAllThreeFormats()
    {
        _folder.Write("Spaces.htm", "<html><body><p>T:&nbsp; +31 1</p></body></html>", Encoding.ASCII);
        _folder.Write("Spaces.rtf", @"{\rtf1\ansi T:\~ +31 1}", Encoding.ASCII);
        _folder.Write("Spaces.txt", "T:\u00a0 +31 1", Encoding.Unicode);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update", Name = "Spaces", Replace = new[] { new SignatureTextEdit { Find = "T: +31 1", Replace = "T: +31 2" } },
        });

        SignatureReplacementView view = Assert.Single(outcome.Replacements!);
        Assert.Equal((1, 1, 1), (view.Html, view.Rtf, view.Text));
        Assert.Null(outcome.Advice);
        Assert.Equal(@"{\rtf1\ansi T: +31 2}", File.ReadAllText(Path.Combine(Dir, "Spaces.rtf")));
    }

    [Fact]
    public void Replace_SaysWhichFormatStillSaysWhatItSaid()
    {
        _folder.Write("Uneven.htm", "<html><body><p>Tel 1</p><p>Jan Modaal</p><p>Jan <b>Modaal</b></p></body></html>", Encoding.ASCII);
        _folder.Write("Uneven.txt", "Telephone 1\r\nJan Modaal", Encoding.ASCII);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Uneven",
            Replace = new[]
            {
                new SignatureTextEdit { Find = "Tel 1", Replace = "Tel 2" },
                new SignatureTextEdit { Find = "Jan Modaal", Replace = "Piet Modaal" },
            },
        });

        Assert.Contains("'Tel 1' does not stand in the text version", outcome.Advice, StringComparison.Ordinal);
        Assert.Contains("'Jan Modaal' stands in the html version once more or oftener, where formatting splits it", outcome.Advice, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("old@example.com", "new@example.com", "mailto:old@example.com", true)]
    [InlineData("www.example.com", "www.example.org", "https://example.com/contact", true)]
    [InlineData("T +31 (0)20 123 45 67", "T +31 (0)20 765 43 21", "tel:+31201234567", true)]
    [InlineData("Jan, old@example.com", "Piet, old@example.com", "mailto:old@example.com", false)]
    [InlineData("example.com", "example.org", "https://myexample.com/", false)]
    [InlineData("Jan", "Piet", "mailto:jan@example.com", false)]
    public void Replace_OfAnAddress_SaysThatTheLinkUnderItStays(string shown, string becomes, string link, bool warned)
    {
        _folder.Write("Link.htm", "<html><body><p><a href=\"" + link + "\">" + shown + "</a></p></body></html>", Encoding.ASCII);
        _folder.Write("Link.rtf", @"{\rtf1\ansi {\field{\*\fldinst HYPERLINK """ + link + @"""}{\fldrslt " + shown + "}}}", Encoding.ASCII);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update", Name = "Link", Replace = new[] { new SignatureTextEdit { Find = shown, Replace = becomes } },
        });

        SignatureReplacementView view = Assert.Single(outcome.Replacements!);
        Assert.Equal((1, 1), (view.Html, view.Rtf));
        Assert.Contains(link, File.ReadAllText(Path.Combine(Dir, "Link.htm")), StringComparison.Ordinal);
        if (warned)
        {
            Assert.Contains("A click still goes to " + link + ":", outcome.Advice, StringComparison.Ordinal);
        }
        else
        {
            Assert.Null(outcome.Advice);
        }
    }

    // ------------------------------------------------------------------ names of signatures that are there

    [Fact]
    public void ANameOnlyANewSignatureMayNotHave_IsNoReasonToRefuseOneThatIsThere()
    {
        foreach (string name in new[] { "Firma B.V.", new string('n', 140), "none" })
        {
            Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest { Action = "create", Name = name, BodyText = "x" }));
            SeedSignature(name, withResources: true);

            ManageSignatureOutcome edited = Manage(new ManageSignatureRequest
            {
                Action = "update", Name = name, Replace = new[] { new SignatureTextEdit { Find = "old", Replace = "new" } },
            });
            Assert.False(edited.BackupPath!.EndsWith('.'), "Windows drops a dot at the end of a folder's name");
            Assert.True(File.Exists(Path.Combine(edited.BackupPath, name + ".htm")));

            FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com");
            Manage(SetDefault(name, Profile, "jan@example.com"), store);
            Assert.Equal(new[] { ("k", SignatureDefaults.NewSignatureValueName, name) }, store.Writes);

            Manage(new ManageSignatureRequest { Action = "delete", Name = name });
            Assert.Empty(Directory.GetFileSystemEntries(Dir));
        }

        // What is no file name stays refused, whatever the action.
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest { Action = "delete", Name = @"..\Firma" }));
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest { Action = "delete", Name = "CON" }));
    }

    // ------------------------------------------------------------------ changes that stop half-way, and two at once

    [Fact]
    public void ADeleteThatStopsHalfWay_SaysWhatIsGone_WhatIsLeft_AndWhereTheBackupIs()
    {
        SeedSignature("Doomed", withResources: true, new byte[] { 9 });
        string picture = Path.Combine(Dir, "Doomed_files", "img.png");
        File.SetAttributes(picture, FileAttributes.ReadOnly);
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", newMessage: "Doomed");
        try
        {
            OperationOutcomeException stopped = Assert.ThrowsAny<OperationOutcomeException>(() =>
                Manage(new ManageSignatureRequest { Action = "delete", Name = "Doomed" }, store));

            Assert.Equal(MutationOutcome.Applied, stopped.Outcome);
            Assert.Contains("Deleted: Doomed.htm, Doomed.txt. Still there: Doomed_files", stopped.Message, StringComparison.Ordinal);
            string backup = Assert.Single(Directory.GetDirectories(_folder.BackupRoot));
            Assert.Contains("before are in " + backup + ".", stopped.Message, StringComparison.Ordinal);

            // No file of the signature is left, so nothing may go on naming it - and the name is free again.
            Assert.Equal(new[] { ("k", SignatureDefaults.NewSignatureValueName) }, store.Clears);
            Assert.Contains("No default names the signature any more", stopped.Message, StringComparison.Ordinal);
            ManageSignatureOutcome again = Manage(new ManageSignatureRequest { Action = "create", Name = "Doomed", BodyText = "x" });
            Assert.True(File.Exists(Path.Combine(again.BackupPath!, "Doomed_files", "img.png")), "the folder that was left is backed up too");
        }
        finally
        {
            foreach (string file in Directory.GetFiles(_folder.Root, "*", SearchOption.AllDirectories))
            {
                File.SetAttributes(file, FileAttributes.Normal);
            }
        }
    }

    [Fact]
    public void AnUpdateThatStopsHalfWay_SaysWhatIsWritten_AndLeavesNoScrapsBehind()
    {
        SeedSignature("Held", withResources: false);
        ManageSignatureRequest request = new ManageSignatureRequest
        {
            Action = "update", Name = "Held", Replace = new[] { new SignatureTextEdit { Find = "old", Replace = "new" } },
        };

        using (File.Open(Path.Combine(Dir, "Held.txt"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            OperationOutcomeException half = Assert.ThrowsAny<OperationOutcomeException>(() => Manage(request));
            Assert.Equal(MutationOutcome.Applied, half.Outcome);
            Assert.Contains("Written: Held.htm. Not written: Held.txt.", half.Message, StringComparison.Ordinal);
            Assert.Contains("before are in " + _folder.BackupRoot, half.Message, StringComparison.Ordinal);
        }

        Assert.Contains("new html", File.ReadAllText(Path.Combine(Dir, "Held.htm")), StringComparison.Ordinal);
        Assert.Equal("old text", File.ReadAllText(Path.Combine(Dir, "Held.txt")));
        Assert.Equal(new[] { "Held.htm", "Held.txt" }, Directory.GetFiles(Dir).Select(f => Path.GetFileName(f)).OrderBy(f => f));

        SeedSignature("Held", withResources: false);
        using (File.Open(Path.Combine(Dir, "Held.htm"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            OperationOutcomeException nothing = Assert.ThrowsAny<OperationOutcomeException>(() => Manage(request));
            Assert.Equal(MutationOutcome.Unchanged, nothing.Outcome);
            Assert.Contains("Written: nothing.", nothing.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public async Task OfTwoChangesAtOnce_BothStand()
    {
        // The second begins after the first has read the files and before it writes them - where the first asks for the time.
        SeedSignature("Busy", withResources: false);
        ManageSignatureRequest Edit(string find, string replace) => new ManageSignatureRequest
        {
            Action = "update", Name = "Busy", Replace = new[] { new SignatureTextEdit { Find = find, Replace = replace } },
        };
        Task? second = null;
        File.WriteAllText(Path.Combine(Dir, "Busy.htm"), "<html><body><p>old text</p></body></html>");

        Manage(Edit("old", "new"), utcNow: () =>
        {
            // Without a claim it is through without having waited.
            second ??= Threads.StartedAndWaiting(() => Manage(Edit("text", "words")));
            return DateTime.UtcNow;
        });

        await second!.WaitAsync(TimeSpan.FromSeconds(30));
        Assert.Equal("new words", File.ReadAllText(Path.Combine(Dir, "Busy.txt")));
        Assert.Contains("new words", File.ReadAllText(Path.Combine(Dir, "Busy.htm")), StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ defaults

    [Fact]
    public void SetDefault_OnItsOwn_WritesTheRegistry_AndLeavesTheSignatureFilesAlone()
    {
        // A default can be set without writing the signature anew.
        SeedSignature("Steered", withResources: true);
        Dictionary<string, byte[]> before = Snapshot("Steered");
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "key-hub", "hub@example.com", newMessage: "Previous");

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "set_default",
            Name = "Steered",
            DefaultForProfile = "OUTLOOK",
            DefaultForAccount = "HUB@example.com",
            DefaultForScope = "both",
        }, store);

        Assert.Equal(Profile, outcome.Profile);
        Assert.Equal("hub@example.com", outcome.DefaultSetForAccount);
        Assert.Equal("both", outcome.DefaultSetScope);
        Assert.Null(outcome.BackupPath);
        Assert.Null(outcome.FilesWritten);
        Assert.Contains(("key-hub", SignatureDefaults.NewSignatureValueName, "Steered"), store.Writes);
        Assert.Contains(("key-hub", SignatureDefaults.ReplyForwardSignatureValueName, "Steered"), store.Writes);
        SignatureDefaultChange newChange = Assert.Single(outcome.DefaultsChanged!, c => c.Scope == "new");
        Assert.Equal("Previous", newChange.Previous);
        Assert.Equal("Steered", newChange.Now);
        Assert.Contains("next start", outcome.Advice, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(before, Snapshot("Steered"));
    }

    [Theory]
    [InlineData("new", SignatureDefaults.NewSignatureValueName)]
    [InlineData("reply", SignatureDefaults.ReplyForwardSignatureValueName)]
    public void SetDefault_WithACreate_SingleScope_WritesOnlyThatValue(string scope, string expectedValueName)
    {
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "a@b.example");

        Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "One" + scope,
            BodyText = "x",
            DefaultForProfile = Profile,
            DefaultForAccount = "a@b.example",
            DefaultForScope = scope,
        }, store);

        (string, string, string) write = Assert.Single(store.Writes);
        Assert.Equal(expectedValueName, write.Item2);
    }

    [Fact]
    public void SetDefault_NeedsAnExplicitProfile_ThatExists_AndAnAccountOfThatProfile()
    {
        SeedSignature("S", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore()
            .Account("Home", "k1", "jan@example.com")
            .Account("Work", "k2", "jan@example.com");

        ArgumentException noProfile = Assert.Throws<ArgumentException>(() => Manage(SetDefault("S", null, "jan@example.com"), store));
        Assert.Contains("profile is required", noProfile.Message, StringComparison.Ordinal);
        Assert.Contains("list_signatures lists the profiles", noProfile.Message, StringComparison.Ordinal);

        ArgumentException unknownProfile = Assert.Throws<ArgumentException>(() => Manage(SetDefault("S", "Elsewhere", "jan@example.com"), store));
        Assert.Contains("does not exist", unknownProfile.Message, StringComparison.Ordinal);

        ArgumentException otherAccount = Assert.Throws<ArgumentException>(() => Manage(SetDefault("S", "Home", "piet@example.com"), store));
        Assert.Contains("not a mail account of Outlook profile 'Home'", otherAccount.Message, StringComparison.Ordinal);
        Assert.Empty(store.Writes);

        // The same address in two profiles: only the named profile's entry is written.
        Manage(SetDefault("S", "Work", "jan@example.com"), store);
        Assert.Equal(new[] { ("k2", SignatureDefaults.NewSignatureValueName, "S") }, store.Writes);
    }

    [Fact]
    public void SetDefault_UnknownAccount_IsRejectedBeforeAnyFileWork()
    {
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Never",
            BodyText = "x",
            DefaultForProfile = Profile,
            DefaultForAccount = "stranger@nowhere.test",
            DefaultForScope = "new",
        }, new FakeDefaultsStore().Account(Profile, "k", "a@b.example")));

        Assert.False(File.Exists(Path.Combine(Dir, "Never.htm")), "validation must reject before writing files");
    }

    [Fact]
    public void ClearDefault_ClearsOnlyTheDefaultItNames()
    {
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", newMessage: "Current", replyForward: "Other");

        ArgumentException wrong = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "clear_default", Name = "Other", DefaultForProfile = Profile, DefaultForAccount = "jan@example.com", DefaultForScope = "new",
        }, store));
        Assert.Contains("is 'Current', not 'Other'", wrong.Message, StringComparison.Ordinal);

        ManageSignatureOutcome cleared = Manage(new ManageSignatureRequest
        {
            Action = "clear_default", Name = "current", DefaultForProfile = Profile, DefaultForAccount = "jan@example.com", DefaultForScope = "new",
        }, store);

        Assert.Equal(new[] { ("k", SignatureDefaults.NewSignatureValueName) }, store.Clears);
        SignatureDefaultChange change = Assert.Single(cleared.DefaultsChanged!);
        Assert.Equal("Current", change.Previous);
        Assert.Null(change.Now);
        Assert.Null(cleared.DefaultSetForAccount);
    }

    /// <summary>Of two defaults, the second of which Windows refuses, the first is a change that was made, and is told.</summary>
    [Fact]
    public void SetDefault_ThatStopsAfterTheFirstOfTwo_SaysThatTheFirstIsSet()
    {
        SeedSignature("S", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore
        {
            RefusesWrite = (_, name) => name == SignatureDefaults.ReplyForwardSignatureValueName ? new UnauthorizedAccessException("no") : null,
        }.Account(Profile, "k", "jan@example.com", newMessage: "Before");

        SignatureChangeException stopped = Assert.Throws<SignatureChangeException>(
            () => Manage(SetDefault("S", Profile, "jan@example.com", "both"), store));

        Assert.Equal(MutationOutcome.Applied, stopped.Outcome);
        Assert.Contains("for replies and forwards failed: no", stopped.Message, StringComparison.Ordinal);
        Assert.Contains("for new messages was recorded", stopped.Message, StringComparison.Ordinal);
        SignatureDefaultChange made = Assert.Single(stopped.Done.DefaultsChanged!);
        Assert.Equal(("new", "Before", "S"), (made.Scope, made.Previous, made.Now));
    }

    [Fact]
    public void Delete_ClearsDanglingDefaults_InEveryProfile()
    {
        SeedSignature("Assigned", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore()
            .Account("Home", "k1", "one@example.com", newMessage: "Assigned")
            .Account("Work", "k2", "two@example.com", newMessage: "Other", replyForward: "assigned")
            .Account("Work", "k3", "three@example.com", newMessage: "Other");

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest { Action = "delete", Name = "Assigned" }, store);

        Assert.Equal(
            new[] { ("Home", "one@example.com", "new"), ("Work", "two@example.com", "reply") },
            outcome.DefaultsCleared!.Select(c => (c.Profile, c.Account, c.Scope)));
        Assert.DoesNotContain(store.Clears, c => c.Item1 == "k3");
        Assert.Contains("next start", outcome.Advice, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Delete_WhereOneDefaultCannotBeCleared_ClearsTheOthers_AndNamesBoth()
    {
        SeedSignature("Assigned", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore { RefusesToClear = "k2" }
            .Account("Home", "k1", "one@example.com", newMessage: "Assigned")
            .Account("Work", "k2", "two@example.com", newMessage: "Assigned")
            .Account("Work", "k3", "three@example.com", replyForward: "Assigned");

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest { Action = "delete", Name = "Assigned" }, store);

        Assert.Equal(new[] { ("one@example.com", "new"), ("three@example.com", "reply") }, outcome.DefaultsCleared!.Select(c => (c.Account, c.Scope)));
        Assert.Contains("the new-message default of two@example.com in profile 'Work'", outcome.Advice, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ policy

    [Fact]
    public void Policy_SignaturesDisabled_RefusesEveryWrite()
    {
        SeedSignature("Any", withResources: false);
        FakeSignatureSettings disabled = new FakeSignatureSettings().Policy(SignaturePolicySource.GroupPolicy, disable: true);

        foreach (ManageSignatureRequest request in new[]
        {
            new ManageSignatureRequest { Action = "create", Name = "New", BodyText = "x" },
            new ManageSignatureRequest { Action = "update", Name = "Any", BodyText = "x" },
            new ManageSignatureRequest { Action = "delete", Name = "Any" },
        })
        {
            SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Manage(request, settings: disabled));
            Assert.Equal("signatures_disabled_by_policy", refusal.Reason);
        }

        Assert.True(File.Exists(Path.Combine(Dir, "Any.htm")));
        Assert.False(File.Exists(Path.Combine(Dir, "New.htm")));
    }

    [Theory]
    [InlineData(SignaturePolicySource.GroupPolicy, false)]
    [InlineData(SignaturePolicySource.GroupPolicy, true)]
    [InlineData(SignaturePolicySource.CloudPolicy, false)]
    [InlineData(SignaturePolicySource.Preference, false)] // a deployed default: Outlook's own dialog shuts under it too
    [InlineData(SignaturePolicySource.Preference, true)]
    public void Policy_ADefaultASettingNames_RefusesEveryWrite_ForEitherScope(SignaturePolicySource source, bool namesReplies)
    {
        // While a policy or a deployed setting names a default signature - for one scope is enough - nothing is created, changed
        // or deleted and no default is set or cleared, for the setting's signature or any other and for either scope. Outlook's
        // own Signatures dialog lets a user do none of it then.
        SeedSignature("Corporate", withResources: false);
        SeedSignature("Personal", withResources: true);
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", newMessage: "Personal");
        FakeSignatureSettings settings = namesReplies
            ? new FakeSignatureSettings().Policy(source, reply: "Corporate")
            : new FakeSignatureSettings().Policy(source, newMessage: "Corporate");
        Dictionary<string, byte[]> before = Directory.GetFiles(Dir, "*", SearchOption.AllDirectories).ToDictionary(f => f, File.ReadAllBytes);

        foreach (ManageSignatureRequest request in new[]
        {
            new ManageSignatureRequest { Action = "create", Name = "New one", BodyText = "x" },
            new ManageSignatureRequest { Action = "update", Name = "Personal", BodyHtml = "<p>x</p>", BodyText = "x" },
            new ManageSignatureRequest { Action = "update", Name = "Personal", Replace = new List<SignatureTextEdit> { new() { Find = "old", Replace = "new" } } },
            new ManageSignatureRequest { Action = "delete", Name = "Personal" },
            new ManageSignatureRequest { Action = "delete", Name = "corporate" },
            SetDefault("Personal", Profile, "jan@example.com", "new"),
            SetDefault("Personal", Profile, "jan@example.com", "reply"),
            SetDefault("Personal", Profile, "jan@example.com", "both"),
            new ManageSignatureRequest
            {
                Action = "clear_default", Name = "Personal", DefaultForProfile = Profile, DefaultForAccount = "jan@example.com", DefaultForScope = "new",
            },
        })
        {
            SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Manage(request, store, settings: settings));
            Assert.Equal("default_set_by_policy", refusal.Reason);
            Assert.Contains("'Corporate' for " + (namesReplies ? "replies and forwards" : "new messages"), refusal.Message, StringComparison.Ordinal);
            Assert.Contains("OutlookAI creates, changes or deletes no signature and sets or clears no default", refusal.Message, StringComparison.Ordinal);
            Assert.Contains("Nothing was written.", refusal.Message, StringComparison.Ordinal);
        }

        Assert.Equal(before.Keys.OrderBy(k => k, StringComparer.Ordinal), Directory.GetFiles(Dir, "*", SearchOption.AllDirectories).OrderBy(k => k, StringComparer.Ordinal));
        Assert.All(before, file => Assert.Equal(file.Value, File.ReadAllBytes(file.Key)));
        Assert.Empty(store.Writes);
        Assert.Empty(store.Clears);
        Assert.False(Directory.Exists(_folder.BackupRoot), "a refusal comes before the backup");
    }

    [Fact]
    public void Policy_TheRefusal_NamesWhatTheSettingNames_AndWhere()
    {
        SeedSignature("S", withResources: false);
        FakeSignatureSettings both = new FakeSignatureSettings()
            .Policy(SignaturePolicySource.GroupPolicy, newMessage: "Corporate")
            .Policy(SignaturePolicySource.Preference, reply: "Deployed reply");

        SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Manage(
            new ManageSignatureRequest { Action = "delete", Name = "S" }, settings: both));

        Assert.StartsWith("Group Policy names the default signature 'Corporate' for new messages, and a deployed Outlook setting "
            + "(Common\\MailSettings) 'Deployed reply' for replies and forwards, and while an administrator's setting names a default "
            + "signature, OutlookAI creates", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("One message may still get another signature, or none", refusal.Message, StringComparison.Ordinal);
        Assert.True(File.Exists(Path.Combine(Dir, "S.htm")));
    }

    [Theory]
    [MemberData(nameof(SignatureEnvironmentTests.ValuesThatNameNothing), MemberType = typeof(SignatureEnvironmentTests))]
    public void Policy_AValueThatNamesNothing_LocksNothing(object value)
    {
        // Taken for a name, such a value would make manage_signature read-only.
        Manage(new ManageSignatureRequest { Action = "create", Name = "Allowed", BodyText = "x" },
            settings: new FakeSignatureSettings().DefaultValuesEverywhere(value));
        Assert.True(File.Exists(Path.Combine(Dir, "Allowed.htm")));
    }

    [Fact]
    public void Policy_WithNoSettingNamingADefault_EveryWriteIsAllowed()
    {
        // A DisableSignatures of 0 changes nothing either.
        FakeSignatureSettings settings = new FakeSignatureSettings().Policy(SignaturePolicySource.GroupPolicy, disable: false);
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com");

        Manage(new ManageSignatureRequest { Action = "create", Name = "Mine", BodyText = "x" }, store, settings: settings);
        Manage(SetDefault("Mine", Profile, "jan@example.com", "both"), store, settings: settings);
        Manage(new ManageSignatureRequest { Action = "delete", Name = "Mine" }, store, settings: settings);

        Assert.False(File.Exists(Path.Combine(Dir, "Mine.htm")));
        Assert.Contains(("k", SignatureDefaults.NewSignatureValueName, "Mine"), store.Writes);
    }

    // ------------------------------------------------------------------ roaming

    [Fact]
    public void Roaming_ALocalCopyOfAMailboxSignature_IsNeverEdited_WhileRoamingIsPossible()
    {
        SeedSignature("Work (jan@example.com)", withResources: false);
        FakeSignatureSettings roams = new FakeSignatureSettings().Microsoft365();

        foreach (ManageSignatureRequest request in new[]
        {
            new ManageSignatureRequest { Action = "update", Name = "Work (jan@example.com)", BodyText = "x" },
            new ManageSignatureRequest { Action = "delete", Name = "Work (jan@example.com)" },
            new ManageSignatureRequest { Action = "create", Name = "Other (jan@example.com)", BodyText = "x" },
        })
        {
            SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Manage(request, settings: roams));
            Assert.Equal("managed_in_mailbox", refusal.Reason);
        }

        // With roaming switched off the same file is just a local signature.
        Manage(new ManageSignatureRequest { Action = "update", Name = "Work (jan@example.com)", BodyHtml = "<p>edited</p>", BodyText = "edited" },
            settings: new FakeSignatureSettings().Microsoft365().RoamingSwitchedOff());
        Assert.Equal("edited", File.ReadAllText(Path.Combine(Dir, "Work (jan@example.com).txt")));
    }

    [Fact]
    public void Roaming_AnExchangeAccountsDefaults_AreLeftToOutlook_WhileItsSignaturesMayRoam()
    {
        SeedSignature("S", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore()
            .Account(Profile, "k1", "jan@example.com", kind: MailAccountKind.Exchange)
            .Account(Profile, "k2", "pop@example.com", kind: MailAccountKind.Pop3);

        // Microsoft 365 Apps: possible for every Exchange account.
        SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(
            () => Manage(SetDefault("S", Profile, "jan@example.com"), store, settings: new FakeSignatureSettings().Microsoft365()));
        Assert.Equal("account_may_roam", refusal.Reason);
        Manage(SetDefault("S", Profile, "pop@example.com"), store, settings: new FakeSignatureSettings().Microsoft365());

        // Office LTSC 2024 with no copies of Outlook's own: the local files decide, so the default is written.
        Manage(SetDefault("S", Profile, "jan@example.com"), store, settings: new FakeSignatureSettings().Ltsc2024());
        Assert.Equal(
            new[] { ("k2", SignatureDefaults.NewSignatureValueName, "S"), ("k1", SignatureDefaults.NewSignatureValueName, "S") },
            store.Writes);

        // ...until Outlook keeps a copy of a roaming signature for that account: then the mailbox has them.
        SeedSignature("Work (jan@example.com)", withResources: false);
        SignatureRefusedException evident = Assert.Throws<SignatureRefusedException>(
            () => Manage(SetDefault("S", Profile, "jan@example.com"), store, settings: new FakeSignatureSettings().Ltsc2024()));
        Assert.Equal("account_may_roam", evident.Reason);
        Assert.Contains("local copies of roaming signatures", evident.Message, StringComparison.Ordinal);
        SignatureRefusedException copy = Assert.Throws<SignatureRefusedException>(() => Manage(
            new ManageSignatureRequest { Action = "delete", Name = "Work (jan@example.com)" }, store, settings: new FakeSignatureSettings().Ltsc2024()));
        Assert.Equal("managed_in_mailbox", copy.Reason);
    }

    /// <summary>list_signatures says of each account whether its defaults can be changed, and manage_signature does as it says.</summary>
    [Theory]
    [InlineData("nothing", true, true)]
    [InlineData("signatures disabled", false, false)]
    [InlineData("a default named", false, false)]
    [InlineData("Microsoft 365", true, false)]
    public void TheListing_SaysOfEachAccount_WhatSettingItsDefaultDoes(string setting, bool pop, bool exchange)
    {
        SeedSignature("S", withResources: false);
        foreach ((MailAccountKind kind, bool editable) in new[] { (MailAccountKind.Pop3, pop), (MailAccountKind.Exchange, exchange) })
        {
            FakeSignatureSettings settings = setting switch
            {
                "signatures disabled" => new FakeSignatureSettings().Policy(SignaturePolicySource.GroupPolicy, disable: true),
                "a default named" => new FakeSignatureSettings().Policy(SignaturePolicySource.Preference, newMessage: "Corporate"),
                "Microsoft 365" => new FakeSignatureSettings().Microsoft365(),
                _ => new FakeSignatureSettings().Ltsc2024(),
            };
            FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", kind: kind);

            SignatureEnvironment environment = SignatureEnvironment.Read(store.With(settings), _folder.Root, Dir);
            SignatureAccountView listed = Assert.Single(Assert.Single(SignatureListing.Build(environment, Profile, null, null).Profiles).Accounts);
            Exception? refusal = Record.Exception(() => Manage(SetDefault("S", Profile, "jan@example.com"), store, settings: settings));

            Assert.Equal((editable, editable), (listed.DefaultsEditable, listed.DefaultsLocked == null));
            Assert.Equal(editable, refusal == null);
            Assert.Equal(editable ? 1 : 0, store.Writes.Count);
            if (!editable)
            {
                Assert.IsType<SignatureRefusedException>(refusal);
            }
        }
    }

    // ------------------------------------------------------------------ what may be changed, and what happens to what may not

    /// <summary>Outlook may keep an Exchange account's defaults in the mailbox, so a delete leaves them, also when it stops half-way.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Delete_LeavesADefaultThatOutlookMayKeepInTheMailbox(bool stopsHalfWay)
    {
        SeedSignature("Local", withResources: true);
        FakeDefaultsStore store = new FakeDefaultsStore()
            .Account(Profile, "k1", "jan@example.com", newMessage: "Local", kind: MailAccountKind.Exchange)
            .Account(Profile, "k2", "pop@example.com", newMessage: "Local");
        ManageSignatureOutcome Delete() => Manage(
            new ManageSignatureRequest { Action = "delete", Name = "Local" }, store, settings: new FakeSignatureSettings().Microsoft365());

        string? says;
        using (FileStream? held = stopsHalfWay ? Held(Path.Combine(Dir, "Local_files", "img.png")) : null)
        {
            says = held == null ? Delete().Advice : Assert.Throws<SignatureChangeException>(Delete).Message;
        }

        Assert.Equal(new[] { ("k2", SignatureDefaults.NewSignatureValueName) }, store.Clears);
        Assert.Contains("the new-message default of jan@example.com in profile 'Outlook'", says, StringComparison.Ordinal);
    }

    /// <summary>
    /// Another program can give the entry to another account, or the account another default, between the look at it and the write.
    /// Neither may be written over, not for the second of two defaults either.
    /// </summary>
    [Theory]
    [InlineData("Email", "new@example.com")]
    [InlineData(SignatureDefaults.ReplyForwardSignatureValueName, "Chosen in Outlook")]
    public void SetDefault_LeavesWhatIsNoLongerTheAccountOrTheDefaultThatWasRead(string value, string becomes)
    {
        SeedSignature("S", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", replyForward: "Before");
        SignatureDefaults defaults = new SignatureDefaults(store);
        ProfileAccountEntry read = Assert.Single(defaults.ReadAccounts());
        store.BeforeWrite = () => store.Set(read.Key, value, becomes);

        SignatureChangeException stopped = Assert.Throws<SignatureChangeException>(
            () => Manage(SetDefault("S", Profile, "jan@example.com", "both"), store));

        Assert.Equal(new[] { ("k", SignatureDefaults.NewSignatureValueName, "S") }, store.Writes);
        Assert.Equal(MutationOutcome.Applied, stopped.Outcome);
        Assert.Contains(becomes, stopped.Message, StringComparison.Ordinal);

        store.BeforeWrite = null;
        foreach (string? name in new[] { "S", null })
        {
            Assert.Throws<InvalidOperationException>(() => defaults.Change(read, reply: true, name));
        }

        Assert.Single(store.Writes);
        Assert.Empty(store.Clears);
    }

    /// <summary>
    /// Where Outlook's own copies decide whether signatures roam, a signature that is called like one would from then on count as
    /// one: it could not be changed any more, and neither could the account's defaults.
    /// </summary>
    [Fact]
    public void Create_MakesNoSignatureThatWouldCountAsOutlooksOwnCopy()
    {
        FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", kind: MailAccountKind.Exchange);
        FakeSignatureSettings ltsc = new FakeSignatureSettings().Ltsc2024();

        SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(
            () => Manage(new ManageSignatureRequest { Action = "create", Name = "Work (jan@example.com)", BodyText = "x" }, store, settings: ltsc));

        Assert.Equal("managed_in_mailbox", refusal.Reason);
        Assert.Empty(Directory.GetFileSystemEntries(Dir));
        foreach (string name in new[] { "Work (Jan)", "Work (somebody@example.org)" })
        {
            Manage(new ManageSignatureRequest { Action = "create", Name = name, BodyText = "x" }, store, settings: ltsc);
            Manage(SetDefault(name, Profile, "jan@example.com"), store, settings: ltsc);
        }
    }

    /// <summary>A file's name may begin with a space, so two signatures can differ in that alone.</summary>
    [Fact]
    public void ANameWithASpaceInFront_IsTheSignatureOfThatName_AndNotItsNeighbour()
    {
        const string Spaced = "\u3000Sales";
        foreach ((string name, string other) in new[] { (Spaced, "Sales"), ("Sales", Spaced) })
        {
            File.WriteAllText(Path.Combine(Dir, name + ".txt"), "the text of " + name);
            File.WriteAllText(Path.Combine(Dir, other + ".txt"), "the text of " + other);
            FakeDefaultsStore store = new FakeDefaultsStore().Account(Profile, "k", "jan@example.com", newMessage: name, replyForward: other);
            SignatureEnvironment environment = SignatureEnvironment.Read(store.With(new FakeSignatureSettings()), _folder.Root, Dir);

            Assert.Equal(Path.Combine(Dir, name + ".txt"), environment.FindSignature(name)!.TextPath);
            Manage(new ManageSignatureRequest { Action = "delete", Name = name }, store);

            Assert.Equal(new[] { Path.Combine(Dir, other + ".txt") }, Directory.GetFileSystemEntries(Dir));
            Assert.Equal(new[] { ("k", SignatureDefaults.NewSignatureValueName) }, store.Clears);
        }

        // A space too many still finds the one that is there, and a neighbour is never taken for one that is gone.
        File.WriteAllText(Path.Combine(Dir, "Sales.txt"), "the text of Sales");
        Manage(new ManageSignatureRequest { Action = "delete", Name = " Sales " });
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest { Action = "delete", Name = " Sales " }));
        Assert.Equal(new[] { Path.Combine(Dir, Spaced + ".txt") }, Directory.GetFileSystemEntries(Dir));
    }

    /// <summary>The claim on the folder holds another OutlookAI of this PC back, not Outlook, nor one that uses the folder from another PC.</summary>
    [Theory]
    [InlineData("Busy.txt", "the text of another program", "Another program changed Busy.txt")]
    [InlineData("Busy.htm", null, "The automatic backup of signature 'Busy' failed")]
    [InlineData("Busy.rtf", "{\\rtf1 new}", "Another program changed Busy.rtf")]
    public void AFileThatChangedSinceItWasRead_IsNotWrittenOver(string file, string? becomes, string says)
    {
        SeedSignature("Busy", withResources: false);
        string path = Path.Combine(Dir, file);

        // Here the files are read, and the backup is about to be made.
        OperationOutcomeException refused = Assert.ThrowsAny<OperationOutcomeException>(() => Manage(
            new ManageSignatureRequest
            {
                Action = "update", Name = "Busy", BodyHtml = "<p>mine</p>", BodyText = "mine", BodyRtf = @"{\rtf1 mine}",
            },
            utcNow: () =>
            {
                File.Delete(path);
                if (becomes != null)
                {
                    File.WriteAllText(path, becomes);
                }

                return DateTime.UtcNow;
            }));

        Assert.Equal(MutationOutcome.Unchanged, refused.Outcome);
        Assert.Contains(says, refused.Message, StringComparison.Ordinal);
        Assert.Equal(becomes, File.Exists(path) ? File.ReadAllText(path) : null);
        Assert.DoesNotContain(Directory.GetFiles(Dir), f => File.ReadAllText(f).Contains("mine", StringComparison.Ordinal));
    }

    /// <summary>
    /// A setting that Windows does not let be read is not one that is not there: what it forbids is not known, so nothing is
    /// changed.
    /// </summary>
    [Theory]
    [InlineData(@"Software\Policies\Microsoft\Office\16.0\Common\MailSettings")]
    [InlineData(@"Software\Policies\Microsoft\Office\16.0\Outlook\Setup")]
    [InlineData(@"Software\Microsoft\Office\16.0\Common\General")]
    [InlineData(OfficeBuildInfo.ClickToRunConfigurationKey)]
    public void ASettingThatCannotBeRead_RefusesEveryChange_NamingIt(string key)
    {
        SeedSignature("S", withResources: false);
        FakeDefaultsStore store = new FakeDefaultsStore
        {
            RefusesRead = (read, _) => string.Equals(read, key, StringComparison.OrdinalIgnoreCase) ? new System.Security.SecurityException("no") : null,
        }.Account(Profile, "k", "jan@example.com", newMessage: "S");

        foreach (ManageSignatureRequest request in new[]
        {
            new ManageSignatureRequest { Action = "create", Name = "New", BodyText = "x" },
            new ManageSignatureRequest { Action = "update", Name = "S", BodyHtml = "<p>x</p>", BodyText = "x" },
            new ManageSignatureRequest { Action = "delete", Name = "S" },
            SetDefault("S", Profile, "jan@example.com", "both"),
        })
        {
            SignatureRefusedException refusal = Assert.Throws<SignatureRefusedException>(() => Manage(request, store));
            Assert.Equal("settings_unreadable", refusal.Reason);
            Assert.Contains(key, refusal.Message, StringComparison.Ordinal);
        }

        Assert.Equal(new[] { "S.htm", "S.txt" }, Directory.GetFileSystemEntries(Dir).Select(Path.GetFileName).Order(StringComparer.Ordinal));
        Assert.Equal("old text", File.ReadAllText(Path.Combine(Dir, "S.txt")));
        Assert.Empty(store.Writes);
        Assert.Empty(store.Clears);
    }

    /// <summary>Windows allows a file's name 255 characters. One that is longer is found out before the first file is written.</summary>
    [Fact]
    public void APictureMayHaveAsLongANameAsWindowsAllows_AndNoLonger()
    {
        ManageSignatureRequest Create(string name, int length) => new ManageSignatureRequest
        {
            Action = "create",
            Name = name,
            BodyText = "Jan",
            Pictures = new[] { new SignaturePictureChange { File = new string('p', length - 4) + ".png", Path = _folder.Outside("p.png", TestPictures.Png(1, 1)) } },
        };

        Manage(Create("Fits", 255));
        Assert.Single(Directory.GetFiles(Path.Combine(Dir, "Fits_files")));

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(Create("Over", 256)));
        Assert.Contains("longer than the 255 characters", refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(Directory.GetFileSystemEntries(Dir), e => Path.GetFileName(e).StartsWith("Over", StringComparison.Ordinal));
    }

    [Fact]
    public void AnUpdateThatOnlyTakesPicturesOut_AndStopsHalfWay_SaysWhichAreGone()
    {
        SeedSignature("Pics", withResources: false);
        foreach (string picture in new[] { "a.png", "b.png" })
        {
            _folder.WriteBytes(Path.Combine("Pics_files", picture), TestPictures.Png(1, 1));
        }

        using (Held(Path.Combine(Dir, "Pics_files", "b.png")))
        {
            SignatureChangeException stopped = Assert.Throws<SignatureChangeException>(() => Manage(new ManageSignatureRequest
            {
                Action = "update",
                Name = "Pics",
                Pictures = new[] { new SignaturePictureChange { File = "a.png", Remove = true }, new SignaturePictureChange { File = "b.png", Remove = true } },
            }));

            Assert.Equal(MutationOutcome.Applied, stopped.Outcome);
            Assert.Equal(new[] { "a.png" }, stopped.Done.PicturesRemoved);
            Assert.Contains("Pictures removed: a.png. Still there: b.png", stopped.Message, StringComparison.Ordinal);
        }

        Assert.Equal(new[] { "b.png" }, Directory.GetFiles(Path.Combine(Dir, "Pics_files")).Select(Path.GetFileName));
    }

    /// <summary>
    /// What Outlook would get by itself from another computer, or by a field of Word's, with every mail the signature goes into: an
    /// AI can have it from a mail it read.
    /// </summary>
    [Theory]
    [InlineData("<link rel=stylesheet href=\"//host.invalid/s.css\"><p>Jan</p>")]
    [InlineData("<p style=\"background:url(&quot;\\\\host.invalid\\s\\p.png&quot;)\">Jan</p>")]
    [InlineData("<html><head><style>p { background: u\\72l(/**/'file://host.invalid/s/p.png') }</style></head><body><p>Jan</p></body></html>")]
    [InlineData("<html><head><style>@import \"//host.invalid/s.css\";</style></head><body><p>Jan</p></body></html>")]
    [InlineData("<p>Jan</p><img src=\"%5C%5Chost.invalid%5Cs%5Cp.png\">")]
    [InlineData("<p>Jan</p><v:imagedata src=\"cid:x\" o:href=\"file://host.invalid/s/p.png\"/>")]
    [InlineData("<p>Jan <span style='mso-field-code:\" INCLUDETEXT \\0022C:\\\\\\\\notes.docx\\0022 \"'></span></p>")]
    [InlineData("<p>Jan <!--[if supportFields]><span style='mso-element:field-begin'></span> INCLUDE<b>TEXT</b> &quot;C:\\\\notes.docx&quot; <span style='mso-element:field-separator'></span><![endif]-->x</p>")]
    [InlineData("<p><span style='mso-element:field-begin'></span> INCLUDEPICTURE &quot;\\\\\\\\host.invalid\\\\s\\\\p.png&quot; \\d <span style='mso-element:field-end'></span>Jan</p>")]
    public void Create_RefusesAnHtmlThatHasOutlookGetMoreThanPictures(string html)
    {
        ArgumentException refusal = Assert.Throws<ArgumentException>(
            () => Manage(new ManageSignatureRequest { Action = "create", Name = "Gets", BodyHtml = html }));

        Assert.Contains("body_html would make Outlook get ", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(Directory.GetFileSystemEntries(Dir));
    }

    [Theory]
    [InlineData(@"{\field{\*\fldinst INCLUDETEXT ""C:\\notes.docx""}{\fldrslt x}}")]
    [InlineData(@"{\field{\*\fldinst {\b INCLUDE}{\i PICTURE} \\d ""\\\\\\\\host.invalid\\\\s\\\\p.png""}{\fldrslt x}}")]
    [InlineData(@"{\field{\*\fldinst  \'44DEAUTO excel ""C:\\book.xlsx"" a1}{\fldrslt x}}")]
    [InlineData(@"{\shp{\*\shpinst{\sp{\sn pibName}{\sv file://host.invalid/s/p.png}}}}")]
    [InlineData(@"{\*\template \\\\host.invalid\\s\\t.dotm}")]
    [InlineData(@"{\*\template https://host.invalid/t.dotm}")]
    [InlineData(@"{\object\objautlink{\*\objclass Excel.Sheet.12}{\*\objdata 0105}{\result x}}")]
    public void AnRtfThatHasOutlookGetMoreThanPictures_IsRefused_UnlessItWasThere(string part)
    {
        string rtf = @"{\rtf1\ansi " + part + @" Jan\par}";
        ManageSignatureRequest Update(string body) => new ManageSignatureRequest { Action = "update", Name = "Gets", BodyRtf = body };

        ArgumentException refusal = Assert.Throws<ArgumentException>(
            () => Manage(new ManageSignatureRequest { Action = "create", Name = "New", BodyText = "Jan", BodyRtf = rtf }));
        Assert.Contains("body_rtf would make Outlook get ", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(Directory.GetFileSystemEntries(Dir));

        _folder.Write("Gets.rtf", @"{\rtf1\ansi Jan\par}", Encoding.ASCII);
        Assert.Throws<ArgumentException>(() => Manage(Update(rtf)));
        Assert.Equal(@"{\rtf1\ansi Jan\par}", File.ReadAllText(Path.Combine(Dir, "Gets.rtf")));

        // A person's own signature can have it, and that is no reason to refuse an edit of its text.
        _folder.Write("Gets.rtf", rtf, Encoding.ASCII);
        Manage(Update(rtf.Replace("Jan", "Piet", StringComparison.Ordinal)));
        Assert.Contains("Piet", File.ReadAllText(Path.Combine(Dir, "Gets.rtf")), StringComparison.Ordinal);
    }

    [Fact]
    public void WhatASignatureMayShow_IsNotTakenForSomethingThatIsGot()
    {
        Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Fine",
            BodyHtml = "<html><head><style>p { background:url(https://example.com/b.png); }</style></head><body>"
                + "<p>Jan, INCLUDETEXT \"C:\\notes.docx\", url(//host)</p><img src=\"https://example.com/p.png\"><img src=\"Fine_files/p.png\">"
                + "<a href=\"\\\\server\\share\">our share</a>"
                + "<span style='mso-element:field-begin'></span> INCLUDEPICTURE \"https://example.com/p.png\" \\* MERGEFORMAT \\d "
                + "<span style='mso-element:field-separator'></span><span style='mso-element:field-end'></span>"
                + "<span style='mso-field-code:\" PAGE \"'>1</span></body></html>",
            BodyRtf = @"{\rtf1\ansi{\*\template C:\\Normal.dotm}{\field{\*\fldinst HYPERLINK ""file://server/share""}{\fldrslt our share}}"
                + @"{\field{\*\fldinst INCLUDEPICTURE ""https://example.com/p.png"" \\* MERGEFORMAT \\d}{\fldrslt x}} Jan\par}",
            Pictures = new[] { new SignaturePictureChange { File = "p.png", Path = _folder.Outside("p.png", TestPictures.Png(1, 1)) } },
        });

        Assert.True(File.Exists(Path.Combine(Dir, "Fine.htm")));
    }

    /// <summary>A sentence that says "src=", and an attribute whose name only ends in it, show no picture.</summary>
    [Fact]
    public void Create_ASentenceAboutALogo_IsNoLogo()
    {
        ManageSignatureRequest Create(string html) => new ManageSignatureRequest { Action = "create", Name = "Words", BodyHtml = html };

        Assert.Throws<ArgumentException>(() => Manage(Create("<p>Jan</p><img src=logo.png>")));
        Manage(Create("<p>Our templates say src=\"logo.png\" now.</p><p data-src=\"logo.png\">Jan</p>"));

        Assert.True(File.Exists(Path.Combine(Dir, "Words.htm")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnotherPicture_WarnsThatTheRtfStillShowsTheOldOne_AlsoBesideAnEditOfTheText(bool edits)
    {
        _folder.Write("Logo.htm", "<html><body><p>Tel 1</p><img src=\"Logo_files/p.png\"></body></html>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Logo_files", "p.png"), TestPictures.Png(1, 1, 1));
        _folder.Write("Logo.rtf", @"{\rtf1\ansi Tel 1\par{\pict\pngblip " + TestPictures.Hex(TestPictures.Png(1, 1, 1)) + "}}", Encoding.ASCII);

        ManageSignatureOutcome outcome = Manage(new ManageSignatureRequest
        {
            Action = "update",
            Name = "Logo",
            Replace = edits ? new[] { new SignatureTextEdit { Find = "Tel 1", Replace = "Tel 2" } } : null,
            Pictures = new[] { new SignaturePictureChange { File = "p.png", Path = _folder.Outside("new.png", TestPictures.Png(1, 1, 2)) } },
        });

        Assert.Contains("The RTF rendition embeds its own copies of its pictures", outcome.Advice, StringComparison.Ordinal);
    }

    /// <summary>A list that declares UTF-16 and is stored in UTF-8 is no XML any more.</summary>
    [Theory]
    [InlineData("utf-8")]
    [InlineData("utf-16")]
    [InlineData("utf-16BE")]
    public void Update_Pictures_KeepsTheEncodingOfWordsFileList(string declared)
    {
        Encoding marked = declared == "utf-8" ? new UTF8Encoding(true) : new UnicodeEncoding(declared == "utf-16BE", true);
        SeedFileList("<?xml version=\"1.0\" encoding=\"" + declared.Replace("BE", string.Empty, StringComparison.Ordinal) + "\"?>\r\n"
            + "<xml xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n <o:MainFile HRef=\"../Listed.htm\"/>\r\n <o:File HRef=\"filelist.xml\"/>\r\n</xml>", marked);

        UpdatePictures(new SignaturePictureChange { File = "caf\u00e9.png", Path = _folder.Outside("p.png", TestPictures.Png(1, 1)) });
        Assert.Equal(marked.GetPreamble(), File.ReadAllBytes(FileListPath).Take(marked.GetPreamble().Length));
        Assert.Equal(new[] { "caf\u00e9.png", "filelist.xml" }, ListedPictures());

        UpdatePictures(new SignaturePictureChange { File = "caf\u00e9.png", Remove = true });
        Assert.Equal(marked.GetPreamble(), File.ReadAllBytes(FileListPath).Take(marked.GetPreamble().Length));
        Assert.Equal(new[] { "filelist.xml" }, ListedPictures());
    }

    [Theory]
    [InlineData("<o:File HRef='old.png'/>")]
    [InlineData("<o:File HRef = \"old.png\" />")]
    [InlineData("<o:File\r\n  HRef= 'old.png' />")]
    public void Update_APictureThatGoes_LeavesWordsFileList_HoweverItIsQuotedThere(string entry)
    {
        SeedFileList("<xml xmlns:o=\"urn:schemas-microsoft-com:office:office\">\r\n " + entry + "\r\n <o:File HRef='it&apos;s.png'/>\r\n <o:File HRef=\"filelist.xml\"/>\r\n</xml>", Encoding.ASCII);
        _folder.WriteBytes(Path.Combine("Listed_files", "old.png"), TestPictures.Png(1, 1));

        UpdatePictures(new SignaturePictureChange { File = "old.png", Remove = true });

        Assert.Equal(new[] { "it's.png", "filelist.xml" }, ListedPictures());
    }

    /// <summary>A file's name can begin or end with a wide space, and another file can have that name without it.</summary>
    [Fact]
    public void Update_APictureIsTheOneOfExactlyThatName()
    {
        SeedSignature("Listed", withResources: false);
        _folder.WriteBytes(Path.Combine("Listed_files", "logo.png"), TestPictures.Png(1, 1));
        _folder.WriteBytes(Path.Combine("Listed_files", "\u3000logo.png"), TestPictures.Png(1, 1));

        UpdatePictures(new SignaturePictureChange { File = "\u3000logo.png", Remove = true });
        Assert.Equal(new[] { "logo.png" }, Directory.GetFiles(Path.Combine(Dir, "Listed_files")).Select(Path.GetFileName));

        string path = _folder.Outside("new.png", TestPictures.Png(2, 2));
        Assert.Contains("does not exist", Assert.Throws<ArgumentException>(
            () => UpdatePictures(new SignaturePictureChange { File = "new.png", Path = path + "\u3000" })).Message, StringComparison.Ordinal);
        UpdatePictures(new SignaturePictureChange { File = " new.png ", Path = " " + path + " " });
        Assert.True(File.Exists(Path.Combine(Dir, "Listed_files", "new.png")));
    }

    private string FileListPath => Path.Combine(Dir, "Listed_files", "filelist.xml");

    private void SeedFileList(string xml, Encoding encoding)
    {
        _folder.Write("Listed.htm", "<html><body><p>Jan</p></body></html>", Encoding.ASCII);
        _folder.Write(Path.Combine("Listed_files", "filelist.xml"), xml, encoding);
    }

    private void UpdatePictures(params SignaturePictureChange[] pictures) =>
        Manage(new ManageSignatureRequest { Action = "update", Name = "Listed", Pictures = pictures });

    private string[] ListedPictures() => System.Xml.Linq.XDocument.Load(FileListPath).Root!.Elements()
        .Where(e => e.Name.LocalName == "File").Select(e => e.Attribute("HRef")!.Value).ToArray();

    /// <summary>A file that another program reads, and that can neither be written nor deleted until it is let go.</summary>
    private static FileStream Held(string path) => File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);

    // ------------------------------------------------------------------ validation matrix

    [Theory]
    [InlineData("destroy", "X", "b", null, null, "action must be")]
    [InlineData("", "X", "b", null, null, "action must be")]
    [InlineData("create", "", "b", null, null, "name is required")]
    [InlineData("create", "a/b", "b", null, null, "characters that are not allowed")]
    [InlineData("create", "a\\b", "b", null, null, "characters that are not allowed")]
    [InlineData("create", "a?b", "b", null, null, "characters that are not allowed")]
    [InlineData("create", "CON", "b", null, null, "reserved Windows device name")]
    [InlineData("create", "dot.", "b", null, null, "must not end with a dot")]
    [InlineData("create", "New", null, null, null, "is required for 'create'")]
    [InlineData("delete", "X", "b", null, null, "delete takes no content")]
    [InlineData("create", "New", "b", "a@b.example", null, "default_for.profile is required")]
    [InlineData("create", "New", "b", null, "new", "default_for.profile is required")]
    [InlineData("create", "New", "b", "a@b.example", "everything", "default_for.scope must be")]
    [InlineData("delete", "X", null, "a@b.example", "new", "cannot be combined with delete")]
    [InlineData("set_default", "X", "b", "a@b.example", "new", "set_default takes no content")]
    public void AnInvalidRequest_IsRefusedForWhatIsWrongWithIt_AndChangesNothing(
        string action, string name, string? bodyText, string? account, string? scope, string says)
    {
        // X is there, so a request that is let through changes or deletes it.
        SeedSignature("X", withResources: false);

        ArgumentException refused = Assert.ThrowsAny<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = action,
            Name = name,
            BodyText = bodyText,
            DefaultForAccount = account,
            DefaultForScope = scope,
        }));

        Assert.Contains(says, refused.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { "X.htm", "X.txt" }, Directory.GetFileSystemEntries(Dir).Select(Path.GetFileName).Order(StringComparer.Ordinal));
        Assert.Equal("old text", File.ReadAllText(Path.Combine(Dir, "X.txt")));
    }

    [Fact]
    public void Update_WithOnlyADefault_PointsAtSetDefault()
    {
        SeedSignature("S", withResources: false);

        ArgumentException ex = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "update", Name = "S", DefaultForProfile = Profile, DefaultForAccount = "a@b.example", DefaultForScope = "new",
        }));
        Assert.Contains("set_default", ex.Message, StringComparison.Ordinal);
    }

    /// <summary>What an update without content is told to send is what an update takes.</summary>
    [Fact]
    public void Update_WithNothing_IsToldToSendEveryVersion_NotOneOfThem()
    {
        SeedSignature("S", withResources: false);

        ArgumentException ex = Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest { Action = "update", Name = "S" }));

        Assert.Contains("replace (text edits in place) or pictures, or every version the signature has", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void NameLength_IsCapped()
    {
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = new string('n', SignatureManager.NameMaxChars + 1),
            BodyText = "x",
        }));
    }

    [Fact]
    public void BodySize_IsCappedAtTheSharedBodyCap()
    {
        Assert.Throws<ArgumentException>(() => Manage(new ManageSignatureRequest
        {
            Action = "create",
            Name = "Big",
            BodyText = new string('x', MailService.BodyCharsCap + 1),
        }));
    }

    [Fact]
    public void RtfDerivation_EscapesSpecialsAndNonAscii()
    {
        string rtf = SignatureRtf.FromText("a\\b {c} é 中\r\nsecond");
        Assert.Contains(@"a\\b", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\{c\}", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\'e9", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\u20013?", rtf, StringComparison.Ordinal); // 中, outside the code page
        Assert.Contains(@"\par second", rtf, StringComparison.Ordinal);
        Assert.EndsWith("}", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void ListedAfterCreate_GoneAfterDelete_ViaTheCatalog()
    {
        Manage(new ManageSignatureRequest { Action = "create", Name = "RoundTrip", BodyText = "Hello / World" });
        SignatureInfo listed = Assert.Single(SignatureCatalog.ListSignatures(Dir), s => s.Name == "RoundTrip");
        Assert.NotNull(listed.HtmlPath);
        Assert.NotNull(listed.TextPath);
        Assert.NotNull(listed.RtfPath);
        Assert.Contains("Hello", listed.Excerpt, StringComparison.Ordinal);

        Manage(new ManageSignatureRequest { Action = "delete", Name = "RoundTrip" });
        Assert.DoesNotContain(SignatureCatalog.ListSignatures(Dir), s => s.Name == "RoundTrip");
    }

    // ------------------------------------------------------------------ helpers

    private static ManageSignatureRequest SetDefault(string name, string? profile, string account, string scope = "new")
    {
        return new ManageSignatureRequest
        {
            Action = "set_default", Name = name, DefaultForProfile = profile, DefaultForAccount = account, DefaultForScope = scope,
        };
    }

    private void SeedSignature(string name, bool withResources, byte[]? resourceBytes = null)
    {
        File.WriteAllText(Path.Combine(Dir, name + ".htm"), "<html><body><p>old html of " + name + "</p></body></html>");
        File.WriteAllText(Path.Combine(Dir, name + ".txt"), "old text");
        if (withResources)
        {
            string resources = Path.Combine(Dir, name + "_files");
            Directory.CreateDirectory(resources);
            File.WriteAllBytes(Path.Combine(resources, "img.png"), resourceBytes ?? new byte[] { 0 });
        }
    }

    private Dictionary<string, byte[]> Snapshot(string name)
    {
        return Directory.GetFiles(Dir, "*", SearchOption.AllDirectories)
            .Where(f => Path.GetFileName(f).StartsWith(name, StringComparison.Ordinal) || f.Contains(name + "_files", StringComparison.Ordinal))
            .ToDictionary(f => f, File.ReadAllBytes);
    }

    /// <summary>
    /// The registry with mail accounts alone, each under a short key, for what manage_signature does with their defaults. Which
    /// entries are accounts is in <see cref="SignatureDefaultTargetTests"/>.
    /// </summary>
    private sealed class FakeDefaultsStore : FakeRegistry
    {
        /// <summary>The defaults that were written, by the short key of the account.</summary>
        public new List<(string, string, string)> Writes =>
            base.Writes.Select(w => (ProfileAccountEntries.ShortKey(w.Key), w.Name, (string)w.Value)).ToList();

        /// <summary>The defaults that were taken away, or that should have been.</summary>
        public List<(string, string)> Clears => Deletes.Select(d => (ProfileAccountEntries.ShortKey(d.Key), d.Name)).ToList();

        /// <summary>An account whose values cannot be taken away.</summary>
        public string RefusesToClear
        {
            init => RefusesWrite = (key, _) => ProfileAccountEntries.ShortKey(key) == value ? new UnauthorizedAccessException("no") : null;
        }

        public FakeDefaultsStore Account(
            string profile, string key, string address, string? newMessage = null, string? replyForward = null, MailAccountKind kind = MailAccountKind.Pop3)
        {
            string entry = OutlookProfileRegistry.ProfileKeyPath(profile) + "\\" + OutlookProfileRegistry.AccountsSubKeyName + "\\" + key;
            foreach ((string name, object? value) in kind == MailAccountKind.Exchange
                ? FakeProfileAccountRegistry.Exchange(address, newMessage, replyForward)
                : FakeProfileAccountRegistry.Pop3(address, newMessage, replyForward))
            {
                Set(entry, name, value!);
            }

            return this;
        }
    }
}
