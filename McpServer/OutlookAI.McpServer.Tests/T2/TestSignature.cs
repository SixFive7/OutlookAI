// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The ONE granted temporary test signature: .htm (with a small PNG resource in its
/// _files directory, exercising Word's native image handling) + .txt (excerpt source).
/// Disposal deletes every file/directory it created. Shared by the signature-steering
/// and signature-placement live suites (D38 test regime: only names prefixed
/// <see cref="SignatureCatalog.TestSignaturePrefix"/> may ever be written).
/// </summary>
internal sealed class TestSignature : IDisposable
{
    // Minimal valid 1x1 transparent PNG.
    private static readonly byte[] TinyPng =
    {
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
        0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x62, 0x00, 0x01, 0x00, 0x00,
        0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
        0x42, 0x60, 0x82,
    };

    private readonly string _directory;
    private readonly string _resourceDir;
    private readonly string _txtPath;

    /// <summary>The font, size and colour the styled signature's first line carries (<see cref="Create"/>, <c>styled</c>).</summary>
    public const string StyledFirstLineFont = "Courier New";

    /// <summary>The link a signature made with <c>withLink</c> carries, to a reserved domain, as Word shows it.</summary>
    public const string LinkText = "www.example.com";

    private TestSignature(string name, string directory, bool second, bool styled, bool withPicture, bool withLink, int pictureSide)
    {
        Name = name;
        _directory = directory;
        BodyMarker = (second ? "OutlookAI MCP tweede handtekening " : "OutlookAI MCP testhandtekening ") + name.Substring(name.Length - 6);
        FilePath = Path.Combine(directory, name + ".htm");
        _txtPath = Path.Combine(directory, name + ".txt");
        _resourceDir = Path.Combine(directory, name + "_files");

        if (withPicture)
        {
            Directory.CreateDirectory(_resourceDir);
            File.WriteAllBytes(PicturePath, pictureSide == 1 ? TinyPng : T1.SampleFiles.Scene(pictureSide, pictureSide, System.Drawing.Imaging.ImageFormat.Png));
        }

        File.WriteAllText(FilePath,
            "<html><head><meta charset=\"utf-8\"></head><body>"
            + (styled ? "<p style=\"font-family:'" + StyledFirstLineFont + "';font-size:9.0pt;color:#C00000\">" : "<p>") + "Met vriendelijke groet,</p>"
            + "<p>" + BodyMarker + "</p>"
            + (withLink ? "<p><a href=\"https://" + LinkText + "/\">" + LinkText + "</a></p>" : string.Empty)
            + (withPicture ? "<p><img width=\"" + pictureSide + "\" height=\"" + pictureSide + "\" src=\"" + name + "_files/sigimg.png\" alt=\"logo\"></p>" : string.Empty)
            + "</body></html>");
        File.WriteAllText(_txtPath, "Met vriendelijke groet,\r\n" + BodyMarker + "\r\n" + (withLink ? LinkText + "\r\n" : string.Empty));
    }

    public string Name { get; }

    /// <summary>Distinctive text the signature places into a draft body (order asserts).</summary>
    public string BodyMarker { get; }

    /// <summary>The .htm path (what the override inserts).</summary>
    public string FilePath { get; }

    /// <summary>The picture file its <c>withPicture</c> gives it: one pixel, for a test that wants a picture in a draft too.</summary>
    public string PicturePath => Path.Combine(_resourceDir, "sigimg.png");

    /// <summary>
    /// The run's test signature, in the folder Outlook uses now. <paramref name="label"/> makes a
    /// SECOND one with its own name and its own body marker - what a test swapping one signature for
    /// another needs, since swapping a signature for itself proves nothing. <paramref name="styled"/>
    /// gives its first line a font, size and colour of its own (<see cref="StyledFirstLineFont"/>, 9 pt,
    /// red), as a person's signature often has: what Q222 (a)'s check needs to see whether the text
    /// written above a signature takes the signature's font. <paramref name="withPicture"/> false leaves the
    /// picture out - no <c>_files</c> folder, no <c>img</c> - for the crash hunt's arm that asks whether the
    /// picture is what sets the crash off (runbook 4.15, <c>HuntPlan.SignatureWithoutPictureVariable</c>).
    /// <paramref name="withLink"/> adds a line with a link (<see cref="LinkText"/>), as real signatures often have, and
    /// Word holds as a field once the signature is in a draft. <paramref name="pictureSide"/> is the width and height of its
    /// picture in pixels: a logo a person can see, where one pixel could be taken for a tracking picture.
    /// </summary>
    public static TestSignature Create(
        string runMarker, string? label = null, bool styled = false, bool withPicture = true, bool withLink = false, int pictureSide = 1)
    {
        string name = SignatureCatalog.TestSignaturePrefix + "Sig" + runMarker + (label ?? string.Empty);
        return new TestSignature(name, SignatureCatalog.DefaultSignatureDirectory, label != null, styled, withPicture, withLink, pictureSide);
    }

    public void Dispose()
    {
        TryDelete(() => File.Delete(FilePath));
        TryDelete(() => File.Delete(_txtPath));
        TryDelete(() => Directory.Delete(_resourceDir, recursive: true));

        // Belt: nothing with the test prefix may survive this instance (S3).
        foreach (string leftover in Directory.GetFileSystemEntries(_directory, Name + "*"))
        {
            TryDelete(() =>
            {
                if (Directory.Exists(leftover))
                {
                    Directory.Delete(leftover, recursive: true);
                }
                else
                {
                    File.Delete(leftover);
                }
            });
        }
    }

    private static void TryDelete(Action deletion)
    {
        for (int attempt = 0; attempt < 3; attempt++)
        {
            try
            {
                deletion();
                return;
            }
            catch (IOException) when (attempt < 2)
            {
                Thread.Sleep(500);
            }
            catch (FileNotFoundException)
            {
                return;
            }
            catch (DirectoryNotFoundException)
            {
                return;
            }
        }
    }
}
