// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Xml;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The pictures in the XML that Word writes for a piece of a mail. The samples are cut down from what Word 16.0.17932 wrote in
/// Outlook's compose window (<c>LivePaneTests</c> has Word itself).
/// </summary>
public sealed class WordPicturesTests
{
    private const string Rest = "<wp:extent cx=\"3810000\" cy=\"2857500\"/><a:graphic><a:graphicData><pic:pic><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"\"/></pic:nvPicPr>";
    private const string LocalDpi = "<a:extLst><a:ext uri=\"{28A0092B-C50C-407E-A947-70E740481C1C}\"><a14:useLocalDpi val=\"0\"/></a:ext></a:extLst>";

    /// <summary>A picture in the line of text, as Word writes one.</summary>
    internal static string Inline(string id, string crop = "", string turned = "", string shape = "rect", string look = "", string link = "embed") =>
        "<w:r><w:drawing><wp:inline wp14:anchorId=\"0425540F\" wp14:editId=\"271685C3\">" + Rest
        + $"<pic:blipFill><a:blip r:{link}=\"{id}\">{look}{LocalDpi}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        + $"<pic:spPr><a:xfrm{turned}><a:off x=\"0\" y=\"0\"/></a:xfrm><a:prstGeom prst=\"{shape}\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    /// <summary>The whole of what Word writes: the text, what it refers to, and the files.</summary>
    internal static string Xml(string body, params (string Id, string Name, byte[]? File)[] files) =>
        "<?xml version=\"1.0\" standalone=\"yes\"?>\r\n<?mso-application progid=\"Word.Document\"?>\r\n"
        + "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">"
        + Part("/_rels/.rels", SampleFiles.Relations(("rId1", "officeDocument", "word/document.xml")))
        + Part("/word/document.xml", "<w:document xmlns:w=\"w\" xmlns:wp=\"wp\" xmlns:a=\"a\" xmlns:pic=\"pic\" xmlns:r=\"r\" xmlns:wp14=\"wp14\" xmlns:a14=\"a14\" "
            + "xmlns:mc=\"mc\" xmlns:c=\"c\" xmlns:o=\"o\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:body><w:p>" + body + "</w:p><w:sectPr/></w:body></w:document>")
        + Part("/word/_rels/document.xml.rels", SampleFiles.Relations(files.Select(f => (f.Id, "image", "media/" + f.Name)).ToArray())
            .Replace("Target=\"media/gone.png\"", "Target=\"file:///C:/gone.png\" TargetMode=\"External\"", StringComparison.Ordinal))
        + string.Concat(files.Where(f => f.File != null).Select(f =>
            $"<pkg:part pkg:name=\"/word/media/{f.Name}\" pkg:contentType=\"image/png\" pkg:compression=\"store\"><pkg:binaryData>"
            + Convert.ToBase64String(f.File!, Base64FormattingOptions.InsertLineBreaks) + "</pkg:binaryData></pkg:part>"))
        + Part("/word/styles.xml", "<w:styles xmlns:w=\"w\"><w:pict/></w:styles>") + "</pkg:package>";

    private static string Part(string name, string xml) =>
        $"<pkg:part pkg:name=\"{name}\" pkg:contentType=\"application/xml\"><pkg:xmlData>{xml}</pkg:xmlData></pkg:part>";

    private static byte[] Bytes(byte seed, int length = 70) => Enumerable.Range(0, length).Select(i => (byte)(seed + i)).ToArray();

    [Fact]
    public void EachPictureHasItsOwnFile_InTheOrderOfTheText_AndOneFileCanBeShownTwice()
    {
        byte[] first = Bytes(1);
        byte[] large = Bytes(2, 200000);
        IReadOnlyList<WordPicture?> found = WordPictures.Read(Xml(
            "<w:r><w:t>Text</w:t></w:r>" + Inline("rId5") + Inline("rId4") + Inline("rId5"),
            ("rId4", "image1.png", first), ("rId5", "image2.897890A0", large)));

        Assert.Equal(3, found.Count);
        Assert.Equal(large, found[0]!.File.ToArray());
        Assert.Equal(first, found[1]!.File.ToArray());
        Assert.Same(found[0]!.File, found[2]!.File);
        Assert.Equal((0.0, 0.0, 1.0, 1.0, 0, false), Look(found[0]!.View));
    }

    [Theory]
    [InlineData("<a:srcRect l=\"25000\" b=\"10000\"/>", "", 0.25, 0, 0.75, 0.9, 0, false)]
    [InlineData("<a:srcRect r=\"-3000\"/>", " rot=\"5400000\"", 0, 0, 1, 1, 1, false)]
    [InlineData("<a:srcRect/>", " rot=\"-5400000\"", 0, 0, 1, 1, 3, false)]
    [InlineData("", " rot=\"10800000\" flipH=\"1\"", 0, 0, 1, 1, 2, true)]
    [InlineData("", " flipV=\"1\"", 0, 0, 1, 1, 2, true)]
    [InlineData("", " flipV=\"true\" flipH=\"true\"", 0, 0, 1, 1, 2, false)]
    [InlineData("", " rot=\"1200000\"", 0, 0, 1, 1, 0, false)]
    public void ItIsCutAndTurnedAsTheMailShowsIt(string crop, string turned, double left, double top, double width, double height, int quarters, bool mirrored)
    {
        PictureView view = WordPictures.Read(Xml(Inline("rId4", crop, turned), ("rId4", "image1.jpg", Bytes(1)))).Single()!.View;
        Assert.True(view.TurnedByWord);
        Assert.Equal((left, top, width, height, quarters, mirrored), Look(view));
    }

    [Theory]
    [InlineData("rect", true)]
    [InlineData("roundRect", false)]
    [InlineData("snip1Rect", false)]
    [InlineData("ellipse", false)]
    public void OneInAnotherForm_IsLeftToWord(string shape, bool itsFile) =>
        Assert.Equal(itsFile, WordPictures.Read(Xml(Inline("rId4", shape: shape), ("rId4", "image1.jpg", Bytes(1)))).Single() != null);

    [Fact]
    public void OneWithSoftEdges_IsLeftToWord() =>
        Assert.Null(WordPictures.Read(Xml(
            Inline("rId4").Replace("</a:prstGeom>", "</a:prstGeom><a:effectLst><a:softEdge rad=\"635000\"/></a:effectLst>", StringComparison.Ordinal),
            ("rId4", "image1.jpg", Bytes(1)))).Single());

    [Fact]
    public void OneInOtherColours_AndOneThatIsOnlyLinked_AreLeftToWord()
    {
        Assert.Null(WordPictures.Read(Xml(Inline("rId4", look: "<a:lum bright=\"40000\"/>"), ("rId4", "image1.jpg", Bytes(1)))).Single());
        Assert.Null(WordPictures.Read(Xml(Inline("rId4", link: "link"), ("rId4", "gone.png", null))).Single());
        Assert.Null(WordPictures.Read(Xml(Inline("rId4"), ("rId4", "gone.png", null))).Single());
    }

    /// <summary>Everything Word counts among its InlineShapes has a place in the list, and nothing else has.</summary>
    [Fact]
    public void AChart_AWorkbook_AndALine_HaveAPlace_AndWhatFloatsHasNone()
    {
        const string chart = "<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><c:chart r:id=\"rId7\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        const string workbook = "<w:r><w:object><v:shape style=\"width:378pt\"><v:imagedata r:id=\"rId4\" o:title=\"\"/></v:shape><o:OLEObject/></w:object></w:r>";
        const string line = "<w:r><w:pict><v:rect style=\"width:0;height:1.5pt\" o:hr=\"t\"/></w:pict></w:r>";
        const string olderFloating = "<w:r><w:pict><v:shape style=\"position:absolute;width:10pt\"><v:imagedata r:id=\"rId4\"/></v:shape></w:pict></w:r>";
        string floating = Inline("rId4").Replace("wp:inline", "wp:anchor", StringComparison.Ordinal);
        string boxed = "<mc:AlternateContent><mc:Choice><w:drawing><wp:anchor><w:txbxContent>" + Inline("rId4") + "</w:txbxContent></wp:anchor></w:drawing></mc:Choice>"
            + "<mc:Fallback><w:pict><v:shape style=\"width:1pt\"><w:txbxContent>" + Inline("rId4") + "</w:txbxContent></v:shape></w:pict></mc:Fallback></mc:AlternateContent>";

        IReadOnlyList<WordPicture?> found = WordPictures.Read(Xml(
            chart + olderFloating + workbook + floating + line + boxed + Inline("rId4"), ("rId4", "image1.png", Bytes(1))));
        Assert.Equal(new[] { false, false, false, true }, found.Select(f => f != null));

        // And what floats beside the text, asked for by itself: the older one, which is left to Word, and the picture.
        IReadOnlyList<WordPicture?> beside = WordPictures.Read(Xml(
            chart + olderFloating + workbook + floating + line + Inline("rId4"), ("rId4", "image1.png", Bytes(1))), beside: true);
        Assert.Equal(new[] { false, true }, beside.Select(f => f != null));
    }

    [Fact]
    public void TextAlone_AndWhatIsNotWordsXml()
    {
        Assert.Empty(WordPictures.Read(Xml("<w:r><w:t>Text</w:t></w:r>")));
        Assert.Throws<XmlException>(() => WordPictures.Read(""));
        Assert.Throws<XmlException>(() => WordPictures.Read("<a><b></a>"));
        Assert.Throws<XmlException>(() => WordPictures.Read("<!DOCTYPE a [<!ENTITY b \"c\">]><a>&b;</a>"));
    }

    // ===== What Word draws itself

    /// <summary>The header of a metafile: a box in dots, a sheet in hundredths of a millimetre, on a device of 1000 by 500 dots and 250 by 125 millimetres.</summary>
    private static byte[] Header(int[] box, int[] sheet)
    {
        byte[] header = new byte[108];
        foreach ((int at, int value) in new[] { (0, 1), (4, 108), (72, 1000), (76, 500), (80, 250), (84, 125) }
            .Concat(box.Select((v, i) => (8 + (i * 4), v))).Concat(sheet.Select((v, i) => (24 + (i * 4), v))))
        {
            BitConverter.GetBytes(value).CopyTo(header, at);
        }

        return header;
    }

    /// <summary>Word draws a chart on a sheet as wide as the page: what is white beside it does not go along.</summary>
    [Fact]
    public void OnlyThePartOfTheSheetWithSomethingInIt()
    {
        PictureView view = PictureView.Drawn(Header(new[] { 0, 0, 399, 199 }, new[] { 0, 0, 20000, 10000 }));
        Assert.Equal((0.0, 0.0, 0.5, 0.5), (view.Left, view.Top, Math.Round(view.Width, 9), Math.Round(view.Height, 9)));
        Assert.False(view.TurnedByWord);

        view = PictureView.Drawn(Header(new[] { 80, 40, 399, 399 }, new[] { 0, 0, 20000, 10000 }));
        Assert.Equal((0.1, 0.1, 0.4, 0.9), (view.Left, view.Top, Math.Round(view.Width, 9), Math.Round(view.Height, 9)));
    }

    [Fact]
    public void ASheetThatSaysNothingOfItsBox_GoesWhole()
    {
        string whole = PictureView.Whole.Key;
        Assert.Equal(whole, PictureView.Drawn(Header(new[] { 0, 0, -1, -1 }, new[] { 0, 0, 20000, 10000 })).Key);
        Assert.Equal(whole, PictureView.Drawn(Header(new[] { 0, 0, 100, 100 }, new[] { 0, 0, 0, 0 })).Key);
        Assert.Equal(whole, PictureView.Drawn(new byte[20]).Key);
        Assert.Equal(whole, PictureView.Drawn(new byte[200]).Key);
    }

    [Fact]
    public void TwoThatShowTheSameHaveOneKey()
    {
        PictureView part = new(0.1, 0, 0.2, 0);
        string[] keys = { PictureView.Whole.Key, part.Key, new PictureView(0.1, 0, 0, 0).Key, part.Turned(0, false).Key, part.Turned(90, false).Key, part.Turned(90, true).Key };
        Assert.Equal(keys.Length, keys.Distinct().Count());
        Assert.Equal(new PictureView(0.1, 0, 0.2, 0).Turned(450, true).Key, part.Turned(90, true).Key);
    }

    private static (double, double, double, double, int, bool) Look(PictureView view) =>
        (view.Left, view.Top, view.Width, view.Height, view.Quarters, view.Mirrored);
}
