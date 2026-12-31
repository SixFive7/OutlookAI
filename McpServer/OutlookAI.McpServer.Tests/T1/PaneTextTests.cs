// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// No text of the AI pane is cut off, and an "&amp;" in it is there: every error it can show, and every button a person
/// named, painted by the .NET Framework's own label and button at the size the pane gives them. On 2026-12-28 an installed
/// copy still showed "Then sign in with your Claude subscription in th...", although the pane measured the text and
/// <see cref="PaneLayoutTests"/> passed: it measured with another renderer than a label paints with, and those tests
/// measure with a stand-in.
/// <para>
/// The pane is built only on the maintainer's workstation, so Windows PowerShell, which is the .NET Framework, compiles the
/// pane's own measuring members out of its source, lays out with the <see cref="PaneLayout"/> the add-in carries, and paints
/// into pictures. No window opens.
/// </para>
/// </summary>
public sealed class PaneTextTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "OutlookAI-PaneText-" + Guid.NewGuid().ToString("N"));

    public PaneTextTests()
    {
        Directory.CreateDirectory(_folder);
    }

    public void Dispose()
    {
        Directory.Delete(_folder, recursive: true);
    }

    private const string LongAnswer =
        "Your organization has disabled this model for your account. Ask an administrator to turn it on under Settings, or choose another "
        + "model for this request, and then run the same request again; the request itself was not counted against your limit. More about this is at "
        + "https://support.example.com/en/articles/1234567-which-models-can-i-use-with-my-subscription-and-how-do-i-change-them in the help pages.";

    /// <summary>What the status line can say that takes more than a line, the longest of every kind.</summary>
    private static string[] StatusTexts() => new[]
    {
        ClaudeFailure.OfResult(null, "Not logged in", null),
        ClaudeFailure.NotInstalled(@"D:\Programs\in-a-folder-with-a-long-name\.local\bin\claude.exe"),
        ClaudeFailure.TooOld("--no-session-persistence"),
        "Applied signature \"Sales & Service, R&D\".",
        ClaudeFailure.OfResult(null, LongAnswer, null),
        ClaudeFailure.WithoutResult(null, null, (LongAnswer + " " + LongAnswer).Substring(0, 500)),
        ClaudeProgressText.WaitsForOutlook,
        ClaudeProgressText.LeftWithItsReply,
        DraftWriteReport.Nothing.Explain(ComposeDocument.FloatingDrawingRefusal),
        DraftSelection.AcrossCells + " Claude's answer was not put in, and the draft is as you have it.",
        DraftAnswer.WithSignature(
            DraftAnswer.Read(null, null, null).Done(new DraftWriteReport(
                Array.Empty<string>(), new[] { "[[picture:1]]", "[[table:2 with 2 pictures and 1 chart holding: a]]" }, 4, new[] { 1 }, Array.Empty<string>(), false)),
            "Work, in the language of the mail"),
        DraftReplacement.SignatureQuestion,
    };

    /// <summary>Names with a space: a name of one long word fits no button, and there the pane shows three dots.</summary>
    private static readonly string[] ButtonNames =
    {
        "Proofread", "Translate to English", "More polite please", "Q&A for R&D", "Answer in the language of the sender",
        "Make this one sentence shorter and friendlier than it was before now",
    };

    [Fact]
    public void EveryTextIsPaintedWhole_AtEveryWidthAndScale_WithItsAmpersands()
    {
        const string path = "TaskPane/AITaskPane.cs";
        string[] pane = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs")));
        string[] look = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.Designer.cs")))
            .Where(l => Regex.IsMatch(l, @"this\.lblStatus\.(AutoEllipsis|UseMnemonic|Font) = ")).ToArray();
        string[] buttonLook = pane.Where(l => Regex.IsMatch(l, @"^\s+btn\.(AutoEllipsis|UseMnemonic) = ")).ToArray();
        Assert.Contains(look, l => l.Contains("Font", StringComparison.Ordinal));
        Assert.NotEmpty(buttonLook);
        File.WriteAllText(
            Path.Combine(_folder, "Pane.cs"),
            Program.Replace("/*LOOK*/", string.Join("\n", look), StringComparison.Ordinal)
                .Replace("/*BUTTONLOOK*/", string.Join("\n", buttonLook), StringComparison.Ordinal)
                .Replace("/*MEMBERS*/", Member(pane, "int StatusTextHeight(", path) + Member(pane, "Size MeasureCaption(", path), StringComparison.Ordinal),
            new UTF8Encoding(true));
        File.WriteAllText(Path.Combine(_folder, "statuses.txt"), string.Join("\0", StatusTexts()), new UTF8Encoding(true));
        File.WriteAllText(Path.Combine(_folder, "buttons.txt"), string.Join("\0", ButtonNames), new UTF8Encoding(true));

        string[] said = RunOnTheNetFramework().Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        Assert.True(said.Length > 0 && said[^1].StartsWith("painted ", StringComparison.Ordinal), string.Join("\n", said.TakeLast(30)));
        Assert.True(said.Contains("a label one line too low is seen as cut off"), "the check sees no text that is cut off");
        string[] without = said.Where(l => l.StartsWith("NO AMPERSAND ", StringComparison.Ordinal)).ToArray();
        Assert.True(without.Length == 0, string.Join("\n", without));
        string[] cut = said.Where(l => l.StartsWith("CUT ", StringComparison.Ordinal)).ToArray();
        Assert.True(cut.Length == 0, said[^1] + "; the first of them:\n" + string.Join("\n", cut.Take(20)));
        Assert.True(int.Parse(said[^1].Split(' ')[1], CultureInfo.InvariantCulture) > 1500, said[^1]);
    }

    /// <summary>A member of the pane as it stands in the source, its declaration with its body.</summary>
    private static string Member(string[] pane, string name, string path)
    {
        string declaration = Assert.Single(pane, l => l.StartsWith("        private ", StringComparison.Ordinal) && l.Contains(name, StringComparison.Ordinal)).Trim();
        return declaration + "\n{\n" + SourceText.MemberBody(pane, declaration, "        ", path) + "\n}\n";
    }

    private string RunOnTheNetFramework()
    {
        string core = Path.Combine(
            typeof(PaneTextTests).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().Single(a => a.Key == "AuditLogStressBinDir").Value!,
            "net48", "OutlookAI.Core.dll");
        Assert.True(File.Exists(core), core + " is not there");
        string script = Path.Combine(_folder, "paint.ps1");
        File.WriteAllText(script, """
            param($Core, $Folder)
            $ErrorActionPreference = 'Stop'
            Add-Type -AssemblyName System.Windows.Forms, System.Drawing
            [void][Reflection.Assembly]::LoadFrom($Core)
            Add-Type -Path (Join-Path $Folder 'Pane.cs') -ReferencedAssemblies System.Windows.Forms, System.Drawing, $Core
            $text = { param($name) [IO.File]::ReadAllText((Join-Path $Folder $name)).Split([char]0) }
            [Pane]::PaintAll((& $text 'statuses.txt'), (& $text 'buttons.txt'))
            """, new UTF8Encoding(false));

        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        foreach (string argument in new[] { "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script, "-Core", core, "-Folder", _folder })
        {
            start.ArgumentList.Add(argument);
        }

        using Process host = Process.Start(start)!;
        Task<string> output = host.StandardOutput.ReadToEndAsync();
        Task<string> error = host.StandardError.ReadToEndAsync();
        if (!host.WaitForExit(300_000))
        {
            host.Kill(entireProcessTree: true);
            Assert.Fail("the .NET Framework did not end in 5 minutes");
        }

        return error.GetAwaiter().GetResult() + "\n" + output.GetAwaiter().GetResult();
    }

    /// <summary>
    /// The program Windows PowerShell compiles, in the C# 5 its compiler knows. A text is whole when its label or button shows
    /// the same rows of ink as one with room to spare. A display's scale is played by the font: 8 points at 150 % have the
    /// pixels of 12 points at 100 %.
    /// </summary>
    private const string Program = """
        using System;
        using System.Collections.Generic;
        using System.Drawing;
        using System.Drawing.Imaging;
        using System.Linq;
        using System.Runtime.InteropServices;
        using System.Windows.Forms;
        using OutlookAI.Core.AddIn;

        public sealed class Pane : UserControl
        {
            private const int Spare = 200;     // more room for a text, half of it above a centred one
            private const int Edge = 5;        // a button's own frame, which is not looked at

            private readonly Label lblStatus = new Label();
            private readonly float _scale;

            private Pane(float scale)
            {
                _scale = scale;
                /*LOOK*/
                lblStatus.Font = new Font(lblStatus.Font.FontFamily, lblStatus.Font.Size * scale);
            }

            /*MEMBERS*/

            public static IEnumerable<string> PaintAll(string[] statuses, string[] names)
            {
                var said = new List<string>();
                int painted = 0;
                int cut = 0;
                foreach (float scale in new[] { 1f, 1.25f, 1.5f })
                {
                    var pane = new Pane(scale);
                    var buttons = new List<Control>();
                    foreach (string name in names)
                    {
                        var btn = new Button { Font = new Font("Segoe UI", 8F * scale), Text = name };
                        /*BUTTONLOOK*/
                        buttons.Add(btn);
                        if (!ShowsItsAmpersands(btn))
                            said.Add("NO AMPERSAND " + scale.ToString("P0") + ", button: " + name);
                    }

                    foreach (string status in statuses)
                    {
                        pane.lblStatus.Text = status;
                        if (!ShowsItsAmpersands(pane.lblStatus))
                            said.Add("NO AMPERSAND " + scale.ToString("P0") + ", status line: " + status);
                    }

                    for (int width = PaneLayout.Scaled(150, scale); width <= PaneLayout.Scaled(500, scale); width += 7)
                    {
                        PaneLayout layout = null;
                        foreach (string status in statuses)
                        {
                            pane.lblStatus.Text = status;
                            layout = PaneLayout.For(
                                width, scale, buttons.Count, (index, available) => pane.MeasureOf(buttons[index], available), pane.StatusTextHeight,
                                new PaneHeights(PaneLayout.Scaled(26, scale), PaneLayout.Scaled(170, scale), PaneLayout.Scaled(26, scale)));
                            painted++;
                            if (!Whole(pane.lblStatus, layout.Status.Size, 0))
                            {
                                cut++;
                                said.Add("CUT " + scale.ToString("P0") + ", pane " + width + " wide, status line " + layout.Status.Size + ": " + status.Replace("\n", " / "));
                            }
                        }

                        for (int i = 0; i < buttons.Count; i++)
                        {
                            painted++;
                            if (!Whole(buttons[i], layout.QuickButton(i).Size, Edge))
                            {
                                cut++;
                                said.Add("CUT " + scale.ToString("P0") + ", pane " + width + " wide, button " + layout.QuickButton(i).Size + ": " + buttons[i].Text);
                            }
                        }
                    }

                    pane.lblStatus.Text = statuses[0];
                    var tooLow = new Size(PaneLayout.Scaled(244, scale), pane.StatusTextHeight(PaneLayout.Scaled(244, scale)) - PaneLayout.Scaled(14, scale));
                    if (scale == 1f && !Whole(pane.lblStatus, tooLow, 0))
                        said.Add("a label one line too low is seen as cut off");
                }

                said.Add("painted " + painted + " text(s), " + cut + " of them cut off");
                return said;
            }

            private Size MeasureOf(Control button, int available)
            {
                return MeasureCaption(button, available);
            }

            /// <summary>Whether a text with the sign is painted wider than the same text without it.</summary>
            private static bool ShowsItsAmpersands(Control control)
            {
                string text = control.Text;
                int with = InkWidth(control);
                control.Text = text.Replace("&", "");
                int without = InkWidth(control);
                control.Text = text;
                return with > without || text.IndexOf('&') < 0;
            }

            private static int InkWidth(Control control)
            {
                var size = new Size(900, 60);
                int[] pixels = Pixels(control, size);
                int paper = pixels[pixels.Length - Edge * size.Width - Edge];
                int[] ink = Enumerable.Range(0, pixels.Length)
                    .Where(i => pixels[i] != paper && i / size.Width >= Edge && i / size.Width < size.Height - Edge && i % size.Width >= Edge && i % size.Width < size.Width - Edge)
                    .Select(i => i % size.Width).ToArray();
                return ink.Max() - ink.Min();
            }

            private static bool Whole(Control control, Size size, int edge)
            {
                List<string> given = Rows(control, size, edge);
                List<string> roomy = Rows(control, new Size(size.Width, size.Height + 2 * Spare), edge);
                return given.Count > 0 && string.Join("\n", given) == string.Join("\n", roomy);
            }

            private static int[] Pixels(Control control, Size size)
            {
                control.Size = size;
                int[] pixels = new int[size.Width * size.Height];
                using (var picture = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppArgb))
                {
                    control.DrawToBitmap(picture, new Rectangle(Point.Empty, size));
                    BitmapData data = picture.LockBits(new Rectangle(Point.Empty, size), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
                    picture.UnlockBits(data);
                }

                return pixels;
            }

            /// <summary>What is painted, row by row from the first row with ink to the last.</summary>
            private static List<string> Rows(Control control, Size size, int edge)
            {
                int[] pixels = Pixels(control, size);
                int paper = pixels[edge * size.Width + edge];
                var rows = new List<string>();
                int blank = 0;
                for (int y = edge; y < size.Height - edge; y++)
                {
                    int ink = 0;
                    int hash = 17;
                    for (int x = edge; x < size.Width - edge; x++)
                    {
                        int pixel = pixels[y * size.Width + x];
                        if (pixel != paper)
                            ink++;
                        hash = unchecked(hash * 31 + pixel);
                    }

                    if (ink == 0)
                    {
                        blank++;
                        continue;
                    }

                    for (; blank > 0 && rows.Count > 0; blank--)
                        rows.Add("");
                    blank = 0;
                    rows.Add(ink + " " + hash);
                }

                return rows;
            }
        }
        """;
}
