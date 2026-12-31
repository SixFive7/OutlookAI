// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Text;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Files as people attach them, made by hand, for the tests of what of them goes to Claude.</summary>
internal static class SampleFiles
{
    /// <summary>What the camera's name reads in <see cref="Photo"/>: nothing that is sent may hold it.</summary>
    public const string Camera = "SECRETCAMERA";

    /// <summary>A PDF of two pages, with a text in it.</summary>
    public static string Pdf(string text = "is text here") =>
        "%PDF-1.4\n%\u00e2\u00e3\n1 0 obj << /Type /Catalog /Pages 2 0 R /Outlines 9 0 R >> endobj\n"
        + "2 0 obj << /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >> endobj\n9 0 obj << /Type /Outlines /Count 40 >> endobj\n"
        + "5 0 obj << /Length 40 >> stream\n<< /Type /Pages /Count 99 >> (" + text + ")\nendstream endobj\n"
        + "trailer << /Root 1 0 R >>\nstartxref\n9\n%%EOF";

    /// <summary>Text with one byte for each character, as in a PDF.</summary>
    public static byte[] Bytes(string text) => Encoding.Latin1.GetBytes(text);

    // ===== Office files

    private const string Types = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    /// <summary>The file in which a part of an Office file says which others it uses.</summary>
    public static string Relations(params (string Id, string Kind, string Target)[] relations) =>
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + string.Concat(relations.Select(r => $"<Relationship Id=\"{r.Id}\" Type=\"{Types}{r.Kind}\" Target=\"{r.Target}\"/>")) + "</Relationships>";

    /// <summary>An Office file of these parts, which begins at <paramref name="main"/>.</summary>
    public static byte[] Package(string main, params (string Name, string Xml)[] parts)
    {
        using var file = new MemoryStream();
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach ((string name, string xml) in parts.Prepend(("_rels/.rels", Relations(("r1", "officeDocument", main)))))
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
        }

        return file.ToArray();
    }

    /// <summary>A workbook of one sheet with one line: a word and a price.</summary>
    public static byte[] Workbook(string word, string price) => Package("xl/workbook.xml",
        ("xl/workbook.xml", "<workbook xmlns=\"x\" xmlns:r=\"r\"><sheets><sheet name=\"Prices\" sheetId=\"1\" r:id=\"s1\"/></sheets></workbook>"),
        ("xl/_rels/workbook.xml.rels", Relations(("s1", "worksheet", "worksheets/sheet1.xml"))),
        ("xl/worksheets/sheet1.xml", "<worksheet xmlns=\"x\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>" + word
            + "</t></is></c><c r=\"B1\"><v>" + price + "</v></c></row></sheetData></worksheet>"));

    // ===== Pictures

    /// <summary>What Outlook LTSC 2024 put in the place of a picture on the web that it did not fetch (2026-12-29).</summary>
    public static readonly byte[] NotFetched = Convert.FromBase64String(
        "/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/2wBDAQkJCQwLDBgNDRgy"
        + "IRwhMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjL/wAARCABkAGQDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL"
        + "/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1"
        + "dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQF"
        + "BgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVm"
        + "Z2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD3+iiigAoo"
        + "ooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiii"
        + "gAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigD//2Q==");

    /// <summary>White, with red in the upper left quarter of each side and blue in the lower right.</summary>
    public static byte[] Scene(int width, int height, ImageFormat format, Color? ground = null)
    {
        using var picture = new Bitmap(width, height, PixelFormat.Format32bppArgb);
        using (Graphics graphics = Graphics.FromImage(picture))
        {
            graphics.Clear(ground ?? Color.White);
            graphics.FillRectangle(Brushes.Red, 0, 0, width / 4, height / 4);
            graphics.FillRectangle(Brushes.Blue, width * 3 / 4, height * 3 / 4, width / 4, height / 4);
        }

        using var file = new MemoryStream();
        picture.Save(file, format);
        return file.ToArray();
    }

    /// <summary>
    /// That scene as a phone makes a photo of it, held on its side: how it was held and the camera's name are in the file, and
    /// it is shown turned to the right, higher than it is wide.
    /// </summary>
    public static byte[] Photo(int width, int height)
    {
        byte[] plain = Scene(width, height, ImageFormat.Jpeg);
        byte[] camera = Encoding.ASCII.GetBytes(Camera + "\0");
        byte[] notes = Encoding.ASCII.GetBytes("Exif\0\0II*\0").Concat(new byte[] { 8, 0, 0, 0, 2, 0 })
            .Concat(new byte[] { 0x0F, 0x01, 2, 0, (byte)camera.Length, 0, 0, 0, 38, 0, 0, 0 })
            .Concat(new byte[] { 0x12, 0x01, 3, 0, 1, 0, 0, 0, 6, 0, 0, 0 })
            .Concat(new byte[4]).Concat(camera).ToArray();
        return plain.Take(2).Concat(new byte[] { 0xFF, 0xE1, 0, (byte)(notes.Length + 2) }).Concat(notes).Concat(plain.Skip(2)).ToArray();
    }

    /// <summary>What stands in the four corners, left to right and top to bottom: r, b and w for the colours, - for nothing.</summary>
    public static string Corners(byte[] file)
    {
        using var stream = new MemoryStream(file);
        using var picture = new Bitmap(stream);
        int x = picture.Width - 4;
        int y = picture.Height - 4;
        return string.Concat(new[] { picture.GetPixel(3, 3), picture.GetPixel(x, 3), picture.GetPixel(3, y), picture.GetPixel(x, y) }
            .Select(c => c.A < 128 ? '-' : c.R > 200 && c.B > 200 ? 'w' : c.R > 200 ? 'r' : c.B > 200 ? 'b' : '?'));
    }
}
