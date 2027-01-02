// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What of an attachment goes to Claude: told by its content, and never more than its name when it cannot be read.</summary>
public sealed class DraftFileReaderTests
{
    private static readonly DrawnPicture Drawn = new(new byte[] { 1, 2, 3 }, "image/png", 100, 50, 1);

    private static DraftFile Read(string name, byte[] content, DrawnPicture? drawn = null) =>
        new DraftFileReader((_, _) => drawn).Attachment(name, ContentSource.Of(content));

    private static byte[] Ascii(string text) => SampleFiles.Bytes(text);

    private static readonly string TwoPages = SampleFiles.Pdf();

    [Fact]
    public void ThePictureOutlookPutsForOneItDidNotFetch_GoesByName()
    {
        var reader = new DraftFileReader((_, _) => Drawn);
        DraftFile file = reader.Object("quoted picture 1", "picture", ContentSource.Of(SampleFiles.NotFetched), PictureView.Whole);
        Assert.Equal(DraftFileReader.OnTheWeb, file.OnlyName);
        Assert.True(file.InText);
        Assert.NotEqual(file.Key, reader.Object("quoted picture 2", "picture", ContentSource.Of(SampleFiles.NotFetched), PictureView.Whole).Key);

        // Another picture of that size is drawn.
        byte[] other = SampleFiles.NotFetched.ToArray();
        other[^3] ^= 1;
        Assert.Null(reader.Object("picture:1", "picture", ContentSource.Of(other), PictureView.Whole).OnlyName);
    }

    [Fact]
    public void APdfGoesAsItIs_WithItsPages_WhateverItIsCalled()
    {
        DraftFile file = Read("scan.dat", Ascii(TwoPages));
        Assert.Null(file.OnlyName);
        Assert.True(file.Content!.IsPdf);
        Assert.Equal(2, file.Pages);
        Assert.Equal("PDF of 2 pages", file.What);
    }

    [Fact]
    public void ThePagesInACompressedPartOfAPdf_AreCounted()
    {
        using var packed = new MemoryStream();
        using (var zlib = new ZLibStream(packed, CompressionLevel.Optimal, leaveOpen: true))
        {
            zlib.Write(Ascii("1 0 2 60 << /Type /Catalog /Pages 2 0 R >> << /Count 217 /Kids [ 3 0 R ] /Type /Pages >>"));
        }

        byte[] file = Ascii("%PDF-1.5\n1 0 obj\n<< /Type /ObjStm /Length " + packed.Length + " /Filter /FlateDecode /N 2 /First 9 >>\nstream\n")
            .Concat(packed.ToArray()).Concat(Ascii("\nendstream endobj\nstartxref\n0\n%%EOF")).ToArray();
        Assert.Equal(217, PdfLook.At(file).Pages);
        Assert.Equal("PDF of 217 pages", Read("a.pdf", file).What);
    }

    [Fact]
    public void APdfThatIsLockedOrCutOff_GoesByName()
    {
        Assert.Equal(DraftFileReader.Locked, Read("a.pdf", Ascii(TwoPages.Replace("/Root 1 0 R", "/Root 1 0 R /Encrypt 8 0 R", StringComparison.Ordinal))).OnlyName);
        Assert.Equal(DraftFileReader.Damaged, Read("a.pdf", Ascii(TwoPages.Substring(0, 300))).OnlyName);

        // Neither the word in a text nor the name of another entry is a lock.
        Assert.Null(Read("a.pdf", Ascii(TwoPages.Replace("is text here", "/Encrypt 8 0 R", StringComparison.Ordinal))).OnlyName);
        Assert.Null(Read("a.pdf", Ascii(TwoPages.Replace("/Root 1 0 R", "/Root 1 0 R /EncryptMetadata true", StringComparison.Ordinal))).OnlyName);
    }

    [Fact]
    public void APdfThatNeverFits_IsNamedWithoutReadingIt()
    {
        var large = new byte[18874369];
        Ascii("%PDF-1.4").CopyTo(large, 0);
        Assert.Equal(DraftHandover.TooLarge, Read("groot.pdf", large).OnlyName);
    }

    [Theory]
    [InlineData("a.txt", "EF BB BF 63 61 66 C3 A9", "café")]
    [InlineData("a.txt", "FF FE 63 00 61 00 E9 00", "caé")]
    [InlineData("a.csv", "63 61 66 C3 A9 0D 0A 78", "café\r\nx")]
    [InlineData("zonder", "63 61 66 E9", "café")]
    public void ATextFileGoesAsText_ByItsMarkOrItsEncoding(string name, string bytes, string text)
    {
        DraftFile file = Read(name, Convert.FromHexString(bytes.Replace(" ", "", StringComparison.Ordinal)));
        Assert.Null(file.OnlyName);
        Assert.Equal(text, file.Text);
    }

    [Theory]
    [InlineData("a.zip", "50 4B 03 04 14 00 00 00 00 00", "ZIP file", DraftFileReader.OtherKind)]
    [InlineData("a.txt", "4D 5A 90 00 03 00", "TXT file", DraftFileReader.OtherKind)]
    [InlineData("a.rtf", "7B 5C 72 74 66 31", "RTF file", DraftFileReader.OtherKind)]
    [InlineData("a", "00 01", "file", DraftFileReader.OtherKind)]
    [InlineData("a.b c\u202e", "00 01", "file", DraftFileReader.OtherKind)]
    [InlineData("leeg.txt", "", "TXT file", DraftFileReader.Empty)]
    [InlineData("foto.webp", "52 49 46 46 00 00 00 00 57 45 42 50", "picture", DraftFileReader.OtherPicture)]
    [InlineData("foto.heic", "00 00 00 18 66 74 79 70 68 65 69 63", "picture", DraftFileReader.OtherPicture)]
    [InlineData("foto.jpg", "FF D8 FF E0", "picture", DraftFileReader.OtherPicture)]
    [InlineData("bericht.msg", "41", "mail", "an attached mail")]
    [InlineData("bericht.eml", "41", "mail", "an attached mail")]
    [InlineData("a.docx", "50 4B 03 04 14 00", "DOCX file", DraftFileReader.Damaged)]
    public void AnythingElse_GoesByNameKindAndSize(string name, string bytes, string what, string why)
    {
        byte[] content = Convert.FromHexString(bytes.Replace(" ", "", StringComparison.Ordinal));
        DraftFile file = Read(name, content);
        Assert.Equal(why, file.OnlyName);
        Assert.Equal(what, file.What);
        Assert.Equal(content.Length, file.Size);
        Assert.Null(file.Content);
        Assert.Null(file.Text);
    }

    /// <summary>The kind of file that holds an Office file with a password, an old Office file and a saved mail.</summary>
    [Theory]
    [InlineData("a.docx", "EncryptedPackage", DraftFileReader.Locked)]
    [InlineData("a.xls", "Workbook", DraftFileReader.OtherKind)]
    [InlineData("zonder", "__properties_version1.0", "an attached mail")]
    public void AFileWithNamedParts_IsKnownByThem(string name, string part, string why)
    {
        var file = new byte[4096];
        Convert.FromHexString("D0CF11E0A1B11AE1").CopyTo(file, 0);
        file[30] = 9;
        file[48] = 4;
        Encoding.Unicode.GetBytes(part).CopyTo(file, (5 * 512) + 128);
        Assert.Equal(why, Read(name, file).OnlyName);
    }

    [Fact]
    public void APictureGoesDrawnAnew_AndIsTheSameWhenItsDrawingIs()
    {
        byte[] gif = Ascii("GIF89a and more");
        DraftFile file = Read("logo.gif", gif, Drawn);
        Assert.Null(file.OnlyName);
        Assert.Equal(gif.Length, file.Size);
        Assert.Equal(4, file.Content!.MediaCharacters);
        Assert.Equal(file.Key, Read("logo.gif", Ascii("GIF89a and something else"), Drawn).Key);
        Assert.Equal("picture, the first of its 5 pages", Read("scan.tif", Ascii("II*\0"), new DrawnPicture(new byte[] { 1 }, "image/png", 1, 1, 5)).What);
    }

    [Fact]
    public void WhatWasMadeIsKept_WhileTheDraftHasIt()
    {
        int drawn = 0;
        var reader = new DraftFileReader((_, _) => { drawn++; return Drawn; });
        ContentSource picture = ContentSource.Of(new byte[] { 9 });
        Assert.Equal("picture:1", reader.Object("picture:1", "picture", picture, PictureView.Whole).Name);
        reader.Done();
        Assert.Equal("picture:2", reader.Object("picture:2", "picture", ContentSource.Of(new byte[] { 9 }), PictureView.Whole).Name);
        Assert.Equal(1, drawn);
        reader.Object("picture:2", "picture", picture, new PictureView(0.5, 0, 0, 0));
        Assert.Equal(2, drawn);
        reader.Done();
        reader.Done();
        reader.Object("picture:1", "picture", picture, PictureView.Whole);
        Assert.Equal(3, drawn);
    }
}

/// <summary>The text in Word, Excel and PowerPoint files, made here part by part.</summary>
public sealed class OfficeTextTests
{
    private static string Relations(params (string Id, string Kind, string Target)[] relations) => SampleFiles.Relations(relations);

    private static byte[] Package(string main, params (string Name, string Xml)[] parts) => SampleFiles.Package(main, parts);

    private static DraftFile Read(string name, byte[] file) => new DraftFileReader((_, _) => null).Attachment(name, ContentSource.Of(file));

    private static string Text(string name, byte[] file)
    {
        DraftFile read = Read(name, file);
        Assert.True(read.Text != null, "only by name: " + read.OnlyName);
        return read.Text!;
    }

    private static string Word(string body) => "<w:document xmlns:w=\"w\" xmlns:mc=\"mc\"><w:body>" + body + "</w:body></w:document>";

    private static string Run(string text) => "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    [Fact]
    public void Word_ParagraphsTablesHeadersFootersAndNotes_WithoutWhatWasDeleted()
    {
        string body =
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\"/></w:tabs></w:pPr>" + Run("Beste ") + Run("klant,") + "<w:r><w:tab/><w:t>x &amp; y</w:t><w:br/><w:t>z</w:t></w:r></w:p>"
            + "<w:p><w:pPr><w:numPr><w:numId w:val=\"3\"/></w:numPr></w:pPr>" + Run("punt") + "</w:p>"
            + "<w:p><w:del><w:r><w:delText>weg</w:delText></w:r></w:del><w:ins>" + Run("nieuw") + "</w:ins><w:moveFrom>" + Run("verplaatst") + "</w:moveFrom></w:p>"
            + "<w:p/><w:p/><w:p/>"
            + "<w:tbl><w:tr><w:tc><w:p>" + Run("a") + "</w:p></w:tc><w:tc><w:p/></w:tc><w:tc><w:p>" + Run("c") + "</w:p><w:p>" + Run("d") + "</w:p></w:tc></w:tr>"
            + "<w:tr><w:tc><w:p>" + Run("e") + "</w:p></w:tc></w:tr></w:tbl>"
            + "<w:p><mc:AlternateContent><mc:Choice>" + Run("kader") + "</mc:Choice><mc:Fallback>" + Run("kader") + "</mc:Fallback></mc:AlternateContent>"
            + Run(" eind") + "<w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>";
        byte[] file = Package("word/document.xml",
            ("word/document.xml", Word(body)),
            ("word/_rels/document.xml.rels", Relations(("h1", "header", "header1.xml"), ("h2", "header", "header2.xml"), ("f1", "footer", "footer1.xml"), ("n", "footnotes", "footnotes.xml"), ("c", "comments", "/word/comments.xml"))),
            ("word/header1.xml", "<w:hdr xmlns:w=\"w\"><w:p>" + Run("Kop") + "</w:p></w:hdr>"),
            ("word/header2.xml", "<w:hdr xmlns:w=\"w\"><w:p>" + Run("Kop") + "</w:p></w:hdr>"),
            ("word/footer1.xml", "<w:ftr xmlns:w=\"w\"><w:p>" + Run("Voet") + "</w:p></w:ftr>"),
            ("word/footnotes.xml", "<w:footnotes xmlns:w=\"w\"><w:footnote w:type=\"separator\" w:id=\"0\"><w:p/></w:footnote><w:footnote w:id=\"2\"><w:p>" + Run("de noot") + "</w:p></w:footnote></w:footnotes>"),
            ("word/comments.xml", "<w:comments xmlns:w=\"w\"><w:comment w:id=\"1\" w:author=\"A\"><w:p>" + Run("klopt dit?") + "</w:p></w:comment></w:comments>"));

        Assert.Equal(
            "## Header\nKop\n\nBeste klant,\tx & y\nz\n- punt\nnieuw\n\na | | c d\ne\nkader eind[footnote 2]\n\n## Footer\nVoet\n\n## Footnotes\n[2] de noot\n\n## Comments\nA: klopt dit?",
            Text("a.docx", file));
    }

    /// <summary>Word hides a text by its run, by the run's style, by the paragraph's, or by a style those are based on.</summary>
    [Theory]
    [InlineData("<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>geheim</w:t></w:r>", "")]
    [InlineData("<w:p><w:r><w:rPr><w:rStyle w:val=\"Hidden\"/></w:rPr><w:t>geheim</w:t></w:r>", "")]
    [InlineData("<w:p><w:r><w:rPr><w:rStyle w:val=\"OnHidden\"/></w:rPr><w:t>geheim</w:t></w:r>", "")]
    [InlineData("<w:p><w:r><w:rPr><w:rStyle w:val=\"ShownOnHidden\"/></w:rPr><w:t>te zien</w:t></w:r>", "te zien")]
    [InlineData("<w:p><w:r><w:rPr><w:rStyle w:val=\"Hidden\"/><w:vanish w:val=\"0\"/></w:rPr><w:t>te zien</w:t></w:r>", "te zien")]
    [InlineData("<w:p><w:r><w:rPr><w:vanish w:val=\"false\"/></w:rPr><w:t>te zien</w:t></w:r>", "te zien")]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"HiddenLine\"/></w:pPr><w:r><w:t>geheim</w:t></w:r>", "")]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"Plain\"/></w:pPr><w:r><w:t>te zien</w:t></w:r>", "te zien")]
    public void Word_WhatIsHidden_ByItselfOrByAStyle_StaysHome(string line, string shown)
    {
        byte[] file = Package("word/document.xml",
            ("word/document.xml", Word("<w:p>" + Run("Voor") + "</w:p>" + line + "</w:p><w:p>" + Run("Na") + "</w:p>")),
            ("word/_rels/document.xml.rels", Relations(("s", "styles", "styles.xml"))),
            ("word/styles.xml", "<w:styles xmlns:w=\"w\">"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Plain\"><w:rPr><w:b/></w:rPr></w:style>"
                + "<w:style w:type=\"character\" w:styleId=\"OnHidden\"><w:basedOn w:val=\"Hidden\"/></w:style>"
                + "<w:style w:type=\"character\" w:styleId=\"ShownOnHidden\"><w:basedOn w:val=\"Hidden\"/><w:rPr><w:vanish w:val=\"0\"/></w:rPr></w:style>"
                + "<w:style w:type=\"character\" w:styleId=\"Hidden\"><w:rPr><w:vanish/></w:rPr></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"HiddenLine\"><w:basedOn w:val=\"Plain\"/><w:rPr><w:vanish/></w:rPr></w:style></w:styles>"));

        Assert.Equal("Voor" + (shown.Length == 0 ? "" : "\n" + shown) + "\nNa", Text("a.docx", file).Replace("\n\n", "\n", StringComparison.Ordinal));
    }

    [Fact]
    public void PowerPoint_TheSlidesInTheirOrder_WithTablesAndNotes()
    {
        const string open = "<p:sld xmlns:p=\"p\" xmlns:a=\"a\"><p:cSld>";
        const string close = "</p:cSld></p:sld>";
        static string P(string text) => "<a:p><a:pPr marL=\"0\"/><a:r><a:t>" + text + "</a:t></a:r></a:p>";
        byte[] file = Package("ppt/presentation.xml",
            ("ppt/presentation.xml", "<p:presentation xmlns:p=\"p\" xmlns:r=\"r\"><p:sldIdLst><p:sldId r:id=\"s2\" id=\"256\"/><p:sldId id=\"257\" r:id=\"s1\"/></p:sldIdLst></p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", Relations(("s1", "slide", "slides/slide1.xml"), ("s2", "slide", "slides/slide2.xml"))),
            ("ppt/slides/slide1.xml", open + "<a:tbl><a:tr><a:tc><a:txBody>" + P("a") + "</a:txBody></a:tc><a:tc><a:txBody>" + P("b") + "</a:txBody></a:tc></a:tr></a:tbl>" + close),
            ("ppt/slides/slide2.xml", open + P("Titel") + close),
            ("ppt/slides/_rels/slide2.xml.rels", Relations(("n", "notesSlide", "../notesSlides/notesSlide1.xml"))),
            ("ppt/notesSlides/notesSlide1.xml", "<p:notes xmlns:p=\"p\" xmlns:a=\"a\">" + P("Zeg dit.") + "<a:p><a:fld type=\"slidenum\"><a:t>1</a:t></a:fld></a:p></p:notes>"));

        Assert.Equal("## Slide 1\nTitel\n\n## Notes of slide 1\nZeg dit.\n\n## Slide 2\na | b", Text("a.pptx", file));
    }

    [Fact]
    public void Excel_EachCellAsItShows()
    {
        const string sheet =
            "<worksheet xmlns=\"x\"><sheetData>"
            + "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c></row>"
            + "<row r=\"3\"><c r=\"B3\" s=\"1\"><f>SUM(A1)</f><v>1234.5</v></c><c r=\"C3\" s=\"2\"><v>46384</v></c><c r=\"D3\" t=\"b\"><v>1</v></c><c r=\"E3\" t=\"e\"><v>#N/A</v></c><c r=\"F3\"><v>0.30000000000000004</v></c></row>"
            + "<row r=\"4\"><c r=\"A4\" t=\"inlineStr\"><is><t>in de cel</t></is></c><c r=\"B4\"><f>A1+1</f></c><c r=\"C4\" t=\"str\"><f>IF(1,\"\")</f><v></v></c><c r=\"AB4\" t=\"str\"><v>ver weg</v></c></row>"
            + "<row r=\"5\"><c r=\"A5\" s=\"1\"/></row></sheetData></worksheet>";
        byte[] file = Package("xl/workbook.xml",
            ("xl/workbook.xml", "<workbook xmlns=\"x\" xmlns:r=\"r\"><sheets><sheet name=\"Prijzen\" sheetId=\"1\" r:id=\"s1\"/><sheet name=\"Oud\" sheetId=\"2\" state=\"hidden\" r:id=\"s2\"/></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", Relations(("s1", "worksheet", "worksheets/sheet1.xml"), ("s2", "worksheet", "worksheets/sheet2.xml"), ("t", "sharedStrings", "sharedStrings.xml"), ("y", "styles", "styles.xml"))),
            ("xl/sharedStrings.xml", "<sst xmlns=\"x\"><si><t>Artikel</t></si><si><r><t>Pr</t></r><r><t>ijs</t></r><rPh><t>uitspraak</t></rPh></si></sst>"),
            ("xl/styles.xml", "<styleSheet xmlns=\"x\"><numFmts><numFmt numFmtId=\"164\" formatCode=\"[$€-413]\\ #,##0.00\"/></numFmts><cellStyleXfs><xf numFmtId=\"9\"/></cellStyleXfs><cellXfs><xf numFmtId=\"0\"/><xf numFmtId=\"164\"/><xf numFmtId=\"14\"/></cellXfs></styleSheet>"),
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", Relations(("c", "comments", "../comments1.xml"))),
            ("xl/comments1.xml", "<comments xmlns=\"x\"><commentList><comment ref=\"B3\"><text><r><t>excl. btw</t></r></text></comment></commentList></comments>"),
            ("xl/worksheets/sheet2.xml", "<worksheet xmlns=\"x\"><sheetData/></worksheet>"));

        Assert.Equal(
            "## Sheet \"Prijzen\"\n1 | Artikel | Prijs\n3 |  | € 1,234.50 | 2026-12-28 | TRUE | #N/A | 0.3\n4 | in de cel | =A1+1 | [column AB] ver weg\nComment at B3: excl. btw\n\n## Sheet \"Oud\" (hidden)",
            Text("a.xlsx", file));
    }

    /// <summary>A cell with no more than a format is a column all the same, and a formula without a result is told as the formula.</summary>
    [Theory]
    [InlineData("<c r=\"A1\"><v>1</v></c><c r=\"B1\" s=\"0\"/><c r=\"C1\"><v>3</v></c>", "1 | 1 |  | 3")]
    [InlineData("<c r=\"A1\"><v>1</v></c><c r=\"B1\" s=\"0\"/>", "1 | 1")]
    [InlineData("<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v/></c>", "1 | 1 | =A1+1")]
    [InlineData("<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v></v></c>", "1 | 1 | =A1+1")]
    public void Excel_ARowKeepsItsColumns(string cells, string shown)
    {
        byte[] file = Package("xl/workbook.xml",
            ("xl/workbook.xml", "<workbook xmlns=\"x\" xmlns:r=\"r\"><sheets><sheet name=\"Prijzen\" sheetId=\"1\" r:id=\"s1\"/></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", Relations(("s1", "worksheet", "worksheets/sheet1.xml"))),
            ("xl/worksheets/sheet1.xml", "<worksheet xmlns=\"x\"><sheetData><row r=\"1\">" + cells + "</row></sheetData></worksheet>"));
        Assert.Equal(shown, Text("a.xlsx", file).Split('\n')[1]);
    }

    [Fact]
    public void AnArchiveIsWhatIsInIt_NotWhatItIsCalled()
    {
        byte[] word = Package("word/document.xml", ("word/document.xml", Word("<w:p>" + Run("hallo") + "</w:p>")));
        Assert.Equal("hallo", Read("a.zip", word).Text);
        Assert.Equal("ZIP file, its text without layout and pictures", Read("a.zip", word).What);
        Assert.Equal(DraftFileReader.OtherKind, Read("a.zip", Package("x.xml", ("x.xml", "<other/>"))).OnlyName);
        Assert.Equal(DraftFileReader.Damaged, Read("a.docx", Package("x.xml", ("x.xml", "<other/>"))).OnlyName);
        Assert.Equal(DraftFileReader.Damaged, Read("a.docx", Package("word/document.xml", ("word/document.xml", "<w:document xmlns:w=\"w\"><w:body>"))).OnlyName);
        Assert.Equal(DraftFileReader.Damaged, Read("a.docx", word.Take(word.Length - 60).ToArray()).OnlyName);
        Assert.Equal("without text", Read("a.docx", Package("word/document.xml", ("word/document.xml", Word("<w:p/>")))).OnlyName);
    }

    /// <summary>
    /// A zip can name a part as no file on Windows can be named. The add-in's .NET throws at that what no other damaged file
    /// makes it throw, so its own build is asked.
    /// </summary>
    [Fact]
    public async Task APartWhoseNameNoFileCanHave_IsNoReasonToRefuseTheRequest()
    {
        byte[] file = Package("word/document.xml", ("word/document.xml", Word("<w:p>" + Run("hallo") + "</w:p>")), ("word/aXb.xml", "<x/>"));
        for (int at = 0; at < file.Length - 2; at++)
        {
            if (file[at] == 'a' && file[at + 1] == 'X' && file[at + 2] == 'b')
            {
                file[at + 1] = (byte)'|';
            }
        }

        Assert.Equal("hallo", Read("a.docx", file).Text);
        string path = Path.Combine(Path.GetTempPath(), "OutlookAI-T1-" + Guid.NewGuid().ToString("N") + ".docx");
        File.WriteAllBytes(path, file);
        try
        {
            (int exitCode, string said) = await StressProgram.Run(StressProgram.Net48, TimeSpan.FromMinutes(1), "read-file", StressProgram.Quote(path));
            Assert.Equal((0, DraftFileReader.Damaged), (exitCode, said.Trim()));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ADocumentWithEntities_IsNotRead()
    {
        const string xml = "<!DOCTYPE x [<!ENTITY a SYSTEM \"file:///C:/Windows/win.ini\">]><w:document xmlns:w=\"w\"><w:p><w:r><w:t>&a;</w:t></w:r></w:p></w:document>";
        Assert.Equal(DraftFileReader.Damaged, Read("a.docx", Package("word/document.xml", ("word/document.xml", xml))).OnlyName);
    }

    /// <summary>A few hundred kilobytes that unpack to more than Outlook has room for, each in another way.</summary>
    [Theory]
    [InlineData("<w:p><w:r><w:t>", "a", 6000000, "</w:t></w:r></w:p>")]
    [InlineData("<w:p x=\"", "a", 6000000, "\"/>")]
    [InlineData("<w:p><w:r><w:delText>", "a", 6000000, "</w:delText></w:r></w:p>")]
    [InlineData("", "<w:p>", 501, "")]
    [InlineData("", "<w:p/>", 5000001, "")]
    public void AnArchiveMadeToFillTheMemory_StopsAtTheLimit(string before, string piece, int times, string after)
    {
        string xml = Word(before + string.Concat(Enumerable.Repeat(piece, times)) + after);
        Assert.Equal(DraftFileReader.TooMuchText, Read("a.docx", Package("word/document.xml", ("word/document.xml", xml))).OnlyName);
    }

    [Fact]
    public void LongTextsInAttributes_StopToo_BecauseTheyAreKept()
    {
        string kept = new('a', 500000);
        byte[] Linking(int times) => Package("word/document.xml",
            ("word/document.xml", Word("<w:p>" + Run("x") + "</w:p>")),
            ("word/_rels/document.xml.rels", Relations(Enumerable.Range(0, times).Select(i => ("r" + i, "hyperlink", i + kept)).ToArray())));
        Assert.Equal("x", Text("a.docx", Linking(3)));
        Assert.Equal(DraftFileReader.TooMuchText, Read("a.docx", Linking(25)).OnlyName);
    }

    [Fact]
    public void ManyDifferentNames_StopToo_BecauseTheReaderKeepsThem()
    {
        string xml = Word(string.Concat(Enumerable.Range(0, 200000).Select(i => "<n" + i + "/>")));
        Assert.Equal(DraftFileReader.TooMuchText, Read("a.docx", Package("word/document.xml", ("word/document.xml", xml))).OnlyName);
    }
}

/// <summary>A number as Excel shows it, written the same on every PC.</summary>
public sealed class SheetNumberTests
{
    [Theory]
    [InlineData("General", "1234.5", "1234.5")]
    [InlineData("0", "2.6", "3")]
    [InlineData("0.00", "-1.005", "-1.01")]
    [InlineData("#,##0.00", "1234567.891", "1,234,567.89")]
    [InlineData("#,##0", "12", "12")]
    [InlineData("0.0##", "1.5", "1.5")]
    [InlineData("00000", "42", "00042")]
    [InlineData("0%", "0.075", "8%")]
    [InlineData("0.0%", "0.075", "7.5%")]
    [InlineData("0.00E+00", "12345", "1.23E+04")]
    [InlineData("#,##0.0,,\" M\"", "1250000", "1.3 M")]
    [InlineData("#,##0.00;[Red](#,##0.00)", "-12.5", "(12.50)")]
    [InlineData("#,##0.00;[Red]-#,##0.00", "-12.5", "-12.50")]
    [InlineData("_-* #,##0.00\\ \"€\"_-;-* #,##0.00\\ \"€\"_-;_-* \"-\"??\\ \"€\"_-;_-@_-", "-1234.5", "-1,234.50 €")]
    [InlineData("_ [$€-2]\\ * #,##0.00_ ", "1234.5", "€ 1,234.50")]
    [InlineData("0 \"stuks\"", "3", "3 stuks")]
    [InlineData("# ?/?", "0.5", "0.5")]
    [InlineData("@", "7", "7")]
    [InlineData("000-0000", "5551234", "5551234")]
    [InlineData("dd-mm-yyyy", "46384", "2026-12-28")]
    [InlineData("[$-413]d mmmm yyyy;@", "46384", "2026-12-28")]
    [InlineData("d-m-yy h:mm", "46384.5", "2026-12-28 12:00")]
    [InlineData("h:mm:ss AM/PM", "0.75", "18:00:00")]
    [InlineData("mmm-yy", "46384", "2026-12")]
    [InlineData("[h]:mm:ss", "1.5", "36:00:00")]
    [InlineData("dd-mm-yyyy", "0", "0")]
    [InlineData("dd-mm-yyyy", "-5", "-5")]
    [InlineData("dd-mm-yyyy", "1", "1900-01-01")]
    [InlineData("dd-mm-yyyy", "61", "1900-03-01")]
    [InlineData("dd-mm-yyyy", "59", "1900-02-28")]
    [InlineData("dd-mm-yyyy", "60", "1900-02-29")]
    [InlineData("0.00", "geen getal", "geen getal")]
    [InlineData("[>=100]0;0.0", "12.34", "12.34")]
    [InlineData("[>=100]0;[<10]0.00;0.0", "12.34", "12.34")]
    [InlineData("0;[<-100]-0.0;0.00", "12.34", "12.34")]
    public void AFormatShowsANumber(string code, string value, string shown)
    {
        Assert.Equal(shown, SheetNumber.Of(code).Show(value, from1904: false));
    }

    [Fact]
    public void TheFormatsExcelKnowsByNumber_AndDaysCountedFrom1904()
    {
        Assert.Equal("1,234.50", SheetNumber.BuiltIn(4).Show("1234.5", false));
        Assert.Equal("2026-12-28", SheetNumber.BuiltIn(14).Show("46384", false));
        Assert.Equal("2026-12-28", SheetNumber.BuiltIn(14).Show("44922", true));
        Assert.Equal("1904-01-01", SheetNumber.BuiltIn(14).Show("0", true));
        Assert.Equal("1234.5", SheetNumber.BuiltIn(49).Show("1234.5", false));
    }

    /// <summary>Excel has more of them in the languages of East Asia, and a file does not say which it was made in.</summary>
    [Theory]
    [InlineData(32, "12:00")]
    [InlineData(33, "12:00:00")]
    [InlineData(34, "2026-12-28 12:00")]
    [InlineData(35, "2026-12-28 12:00")]
    [InlineData(55, "2026-12-28 12:00")]
    [InlineData(56, "2026-12-28 12:00")]
    public void TheNumbersOfEastAsianFormats_AreATimeOrADate(int id, string shown) =>
        Assert.Equal(shown, SheetNumber.BuiltIn(id).Show("46384.5", false));
}

/// <summary>
/// Pictures drawn anew: nothing of the file but what shows. The class is compiled into this project from Core's source,
/// because Core has it only in the build that the add-in uses.
/// </summary>
public sealed class PictureDrawingTests
{
    private static byte[] Scene(int width, int height, ImageFormat format, Color? ground = null) => SampleFiles.Scene(width, height, format, ground);

    private static DrawnPicture Draw(byte[] file, PictureView? visible = null)
    {
        DrawnPicture? drawn = PictureDrawing.Draw(ContentSource.Of(file), visible ?? PictureView.Whole);
        Assert.NotNull(drawn);
        return drawn!;
    }

    private static string Corners(DrawnPicture drawn)
    {
        using var stream = new MemoryStream(drawn.File);
        using var picture = new Bitmap(stream);
        Assert.Equal((drawn.Width, drawn.Height), (picture.Width, picture.Height));
        return SampleFiles.Corners(drawn.File);
    }

    [Fact]
    public void TheLongestSideIs1568_AndASmallOneStaysAsItIs()
    {
        DrawnPicture large = Draw(Scene(3000, 1500, ImageFormat.Png));
        Assert.Equal((1568, 784), (large.Width, large.Height));
        Assert.Equal("rwwb", Corners(large));
        DrawnPicture small = Draw(Scene(200, 100, ImageFormat.Bmp));
        Assert.Equal((200, 100, "image/png"), (small.Width, small.Height, small.MediaType));
        Assert.Equal("rwwb", Corners(small));
    }

    [Fact]
    public void OnlyThePartThatShows()
    {
        byte[] file = Scene(400, 400, ImageFormat.Png);
        DrawnPicture corner = Draw(file, new PictureView(0.5, 0.5, 0, 0));
        Assert.Equal((200, 200), (corner.Width, corner.Height));
        Assert.Equal("wwwb", Corners(corner));
        Assert.Equal("rrrr", Corners(Draw(file, new PictureView(0, 0, 0.8, 0.8))));
        Assert.Equal(400, Draw(file, new PictureView(-0.2, -0.2, -0.1, 0)).Width);
        Assert.Equal(1, Draw(file, new PictureView(0.7, 0, 0.7, 0)).Width);
    }

    /// <summary>A photo as a phone makes it: which way it was held, the camera and the place are in the file.</summary>
    [Fact]
    public void APhotoIsTurnedAsItWasHeld_AndNothingElseOfItsNotesGoesAlong()
    {
        byte[] photo = SampleFiles.Photo(400, 200);
        Assert.Contains(SampleFiles.Camera, Encoding.Latin1.GetString(photo), StringComparison.Ordinal);

        DrawnPicture drawn = Draw(photo);
        Assert.Equal((200, 400, "image/jpeg"), (drawn.Width, drawn.Height, drawn.MediaType));
        Assert.Equal("wrbw", Corners(drawn));
        Assert.DoesNotContain(SampleFiles.Camera, Encoding.Latin1.GetString(drawn.File), StringComparison.Ordinal);
        Assert.DoesNotContain("Exif", Encoding.Latin1.GetString(drawn.File), StringComparison.Ordinal);
    }

    /// <summary>
    /// In a mail Word says how a photo is turned, and what its file says does not count. The part that shows is told in the
    /// photo as it is stored, before that turning.
    /// </summary>
    [Fact]
    public void InAMailItIsCutAsItIsStored_AndThenTurnedAsWordSays()
    {
        byte[] photo = SampleFiles.Photo(400, 200);
        DrawnPicture asStored = Draw(photo, PictureView.Whole.Turned(0, false));
        Assert.Equal((400, 200, "rwwb"), (asStored.Width, asStored.Height, Corners(asStored)));

        DrawnPicture turned = Draw(photo, PictureView.Whole.Turned(90, false));
        Assert.Equal((200, 400, "wrbw"), (turned.Width, turned.Height, Corners(turned)));

        DrawnPicture withoutItsLeft = Draw(photo, new PictureView(0.5, 0, 0, 0).Turned(90, false));
        Assert.Equal((200, 200, "wwbw"), (withoutItsLeft.Width, withoutItsLeft.Height, Corners(withoutItsLeft)));

        Assert.Equal("bwwr", Corners(Draw(photo, PictureView.Whole.Turned(180, false))));
        Assert.Equal("wrbw", Corners(Draw(photo, PictureView.Whole.Turned(0, true))));
        Assert.Equal("bwwr", Corners(Draw(photo, PictureView.Whole.Turned(90, true))));
    }

    [Fact]
    public void WhatIsSeenThroughStaysSo_AndAPhotoSavedAsPngGoesAsJpeg()
    {
        DrawnPicture clear = Draw(Scene(400, 200, ImageFormat.Png, Color.Transparent));
        Assert.Equal("image/png", clear.MediaType);
        Assert.Equal("r--b", Corners(clear));

        using var noise = new Bitmap(600, 400, PixelFormat.Format24bppRgb);
        byte[] grain = RandomNumberGenerator.GetBytes(noise.Width * noise.Height * 3);
        for (int i = 0; i < noise.Width * noise.Height; i++)
        {
            noise.SetPixel(i % noise.Width, i / noise.Width, Color.FromArgb(grain[i * 3], grain[(i * 3) + 1], grain[(i * 3) + 2]));
        }

        using var file = new MemoryStream();
        noise.Save(file, ImageFormat.Png);
        DrawnPicture photo = Draw(file.ToArray());
        Assert.Equal("image/jpeg", photo.MediaType);
        Assert.True(photo.File.Length * 3 < file.Length, photo.File.Length + " of " + file.Length);
    }

    /// <summary>What Word draws of a chart is a metafile: lines on a sheet as wide as the page, with nothing behind them.</summary>
    [Fact]
    public void AMetafileIsDrawnOnWhite_WithoutTheEmptyRestOfItsSheet()
    {
        using var file = new MemoryStream();
        using (var screen = Graphics.FromHwnd(IntPtr.Zero))
        {
            IntPtr device = screen.GetHdc();
            using (var sheet = new Metafile(file, device, new Rectangle(0, 0, 600, 300), MetafileFrameUnit.Pixel, EmfType.EmfOnly))
            using (Graphics graphics = Graphics.FromImage(sheet))
            {
                graphics.FillRectangle(Brushes.Red, 0, 0, 50, 25);
                graphics.FillRectangle(Brushes.Blue, 150, 75, 50, 25);
            }

            screen.ReleaseHdc(device);
        }

        byte[] drawing = file.ToArray();
        DrawnPicture whole = Draw(drawing);
        Assert.Equal("rwww", Corners(whole));
        DrawnPicture part = Draw(drawing, PictureView.Drawn(drawing));
        Assert.Equal("rwwb", Corners(part));
        Assert.InRange(part.Width / (double)whole.Width, 0.31, 0.36);
        Assert.InRange(part.Height / (double)whole.Height, 0.31, 0.37);
    }

    [Fact]
    public void WhatWindowsCannotDraw_OrWouldFillTheMemory_IsNotDrawn()
    {
        Assert.Null(PictureDrawing.Draw(ContentSource.Of(Encoding.ASCII.GetBytes("no picture")), PictureView.Whole));
        Assert.Null(PictureDrawing.Draw(ContentSource.Of(Array.Empty<byte>()), PictureView.Whole));

        // A small file that says it is 60,000 by 60,000 pixels.
        byte[] huge = Scene(10, 10, ImageFormat.Bmp);
        BitConverter.GetBytes(60000).CopyTo(huge, 18);
        BitConverter.GetBytes(60000).CopyTo(huge, 22);
        Assert.Null(PictureDrawing.Draw(ContentSource.Of(huge), PictureView.Whole));
    }
}
