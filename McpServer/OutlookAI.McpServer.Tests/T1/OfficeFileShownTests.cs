// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.IO.Compression;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What an attached Office file says with something else than its words: a negative number that is only red, a slide or a row
/// that is hidden. Without it an AI reads a loss as a gain, or writes in a mail what the file keeps out of sight.
/// </summary>
public sealed class OfficeFileShownTests
{
    private static string Shown(string code, string value) => SheetNumber.Of(code).Show(value, from1904: false);

    private static DraftFile Read(string name, byte[] file) => new DraftFileReader((_, _) => null).Attachment(name, ContentSource.Of(file));

    [Theory]
    [InlineData("0.00;[Red]0.00", "-12.5", "-12.50")]
    [InlineData("#,##0.00;[Red]#,##0.00", "-1234.5", "-1,234.50")]
    [InlineData("#,##0.00;[Red]#,##0.00", "1234.5", "1,234.50")]
    [InlineData("#,##0.00_ ;[Red]#,##0.00\\ ", "-1234.5", "-1,234.50")]
    [InlineData("\"€\" #,##0.00;[Red]\"€\" #,##0.00", "-5", "-€ 5.00")]
    [InlineData("0;0", "-3", "-3")]
    public void ANegativeNumberThatIsOnlyRed_HasItsSign(string code, string value, string shown)
    {
        Assert.Equal(shown, Shown(code, value));
    }

    [Theory]
    [InlineData("0.00;(0.00)", "-12.5", "(12.50)")]
    [InlineData("0.00;[Red]-0.00", "-12.5", "-12.50")]
    [InlineData("0.00\" DR\";0.00\" CR\"", "-12.5", "12.50 CR")]
    public void ANegativeNumberWithASignOrAWordOfItsOwn_KeepsThat(string code, string value, string shown)
    {
        Assert.Equal(shown, Shown(code, value));
    }

    [Theory]
    [InlineData("dd-mm-yyyy", "2958465", "9999-12-31")]
    [InlineData("dd-mm-yyyy", "2958465.999999", "9999-12-31")]
    [InlineData("dd-mm-yyyy h:mm:ss", "2958465.99999999", "9999-12-31 23:59:59")]
    [InlineData("dd-mm-yyyy", "2958466", "2958466")]
    public void TheLastMomentOfTheYear9999_IsADate(string code, string value, string shown)
    {
        Assert.Equal(shown, Shown(code, value));
    }

    [Fact]
    public void AHiddenSlide_IsMarkedAsHidden()
    {
        static string Slide(string show, string text) =>
            "<p:sld xmlns:p=\"p\" xmlns:a=\"a\"" + show + "><p:cSld><a:p><a:r><a:t>" + text + "</a:t></a:r></a:p></p:cSld></p:sld>";
        byte[] file = SampleFiles.Package("ppt/presentation.xml",
            ("ppt/presentation.xml", "<p:presentation xmlns:p=\"p\" xmlns:r=\"r\"><p:sldIdLst><p:sldId r:id=\"s1\"/><p:sldId r:id=\"s2\"/><p:sldId r:id=\"s3\"/></p:sldIdLst></p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", SampleFiles.Relations(("s1", "slide", "slides/slide1.xml"), ("s2", "slide", "slides/slide2.xml"), ("s3", "slide", "slides/slide3.xml"))),
            ("ppt/slides/slide1.xml", Slide("", "one")),
            ("ppt/slides/slide2.xml", Slide(" show=\"0\"", "two")),
            ("ppt/slides/slide3.xml", Slide(" show=\"1\"", "three")));

        Assert.Equal("## Slide 1\none\n\n## Slide 2 (hidden)\ntwo\n\n## Slide 3\nthree", Read("a.pptx", file).Text);
    }

    [Fact]
    public void HiddenTextInADocument_IsLeftOut_AndNothingBesideIt()
    {
        static string Run(string properties, string text) => "<w:r><w:rPr>" + properties + "</w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
        string body = "<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>" + Run("<w:b/>", "seen ") + Run("<w:vanish/><w:b/>", "hidden ")
            + Run("<w:vanish w:val=\"0\"/>", "shown ") + Run("<w:b/><w:rPrChange><w:rPr><w:vanish/></w:rPr></w:rPrChange>", "unhidden ")
            + "<w:r><w:rPr/><w:t>end</w:t></w:r></w:p><w:p>" + Run("<w:vanish w:val=\"true\"/>", "whole line") + "</w:p><w:p>" + Run("", "after") + "</w:p>";
        byte[] file = SampleFiles.Package("word/document.xml",
            ("word/document.xml", "<w:document xmlns:w=\"w\"><w:body>" + body + "</w:body></w:document>"));

        Assert.Equal("seen shown unhidden end\n\nafter", Read("a.docx", file).Text);
    }

    [Fact]
    public void HiddenRowsAndColumns_AreMarkedAsHidden()
    {
        const string sheet = "<worksheet xmlns=\"x\"><cols><col min=\"1\" max=\"1\"/><col min=\"2\" max=\"2\" hidden=\"1\"/><col min=\"4\" max=\"6\" hidden=\"1\"/></cols><sheetData>"
            + "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c></row>"
            + "<row r=\"2\" hidden=\"1\"><c r=\"A2\"><v>3</v></c></row>"
            + "<row r=\"3\"><c r=\"A3\"><v>4</v></c></row></sheetData></worksheet>";
        byte[] file = SampleFiles.Package("xl/workbook.xml",
            ("xl/workbook.xml", "<workbook xmlns=\"x\" xmlns:r=\"r\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"s1\"/></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", SampleFiles.Relations(("s1", "worksheet", "worksheets/sheet1.xml"))),
            ("xl/worksheets/sheet1.xml", sheet));

        Assert.Equal("## Sheet \"S\"\nHidden columns: B, D-F\n1 | 1 | 2\n2 (hidden) | 3\n3 | 4", Read("a.xlsx", file).Text);
    }

    /// <summary>The number at the end of an archive is what its maker wrote there; .NET makes an object for each part before it compares.</summary>
    [Fact]
    public void AnArchiveOfMorePartsThanItSays_StopsAtTheLimit()
    {
        using var made = new MemoryStream();
        using (var zip = new ZipArchive(made, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (int i = 0; i <= 20000; i++)
                zip.CreateEntry("p" + i);
        }

        byte[] file = made.ToArray();
        int end = file.Length - 22;
        Assert.Equal(20001, BitConverter.ToUInt16(file, end + 10));
        file[end + 8] = file[end + 10] = 1;
        file[end + 9] = file[end + 11] = 0;

        Assert.Equal(DraftFileReader.TooMuchText, Read("a.docx", file).OnlyName);
    }
}
