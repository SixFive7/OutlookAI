// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the live tests of a draft's objects do in the Word document of an open compose window: put something in it as a
/// person would, and say in one line what it holds. Only ever handed the document of a tagged draft
/// (<see cref="LiveOutlookTestMailer.WorkInOpenDraft"/>).
/// </summary>
internal static class OpenDraftDocument
{
    /// <summary>
    /// Runs <paramref name="insert"/> with the document's inline or floating shapes and a collapsed range at the start of
    /// paragraph <paramref name="paragraph"/>.
    /// </summary>
    internal static void Insert(object document, int paragraph, string kind, Func<dynamic, object, object?> insert)
    {
        object? shapes = null;
        object? paragraphs = null;
        object? one = null;
        object? range = null;
        object? at = null;
        object? inserted = null;
        try
        {
            paragraphs = ((dynamic)document).Paragraphs;
            one = ((dynamic)paragraphs!).Item(paragraph);
            range = ((dynamic)one!).Range;
            int start = (int)((dynamic)range!).Start;
            at = ((dynamic)document).Range(start, start);
            shapes = kind == "floating" ? ((dynamic)document).Shapes : ((dynamic)document).InlineShapes;
            inserted = insert(shapes!, at!);
        }
        finally
        {
            ComObjects.Release(inserted);
            ComObjects.Release(shapes);
            ComObjects.Release(at);
            ComObjects.Release(range);
            ComObjects.Release(one);
            ComObjects.Release(paragraphs);
        }
    }

    /// <summary>
    /// Puts an Office object, or a <c>chart</c>, at the start of the draft. Not both in one mail: Outlook then often counts the
    /// closed mail's window off twice, and after two such mails it can crash as it ends (runbook section 4.15).
    /// </summary>
    internal static void PutIn(object document, string kind) =>
        Insert(document, 1, "inline", (shapes, at) => kind == "chart"
            ? shapes.AddChart2(201, 51, at)
            : shapes.AddOLEObject(kind, Type.Missing, false, false, Type.Missing, Type.Missing, Type.Missing, at));

    /// <summary>The draft region as one line: its text and the count of what stands in it.</summary>
    internal static string Look(object document)
    {
        int end = ComposeDocument.FindDraftEnd(document);
        object? region = null;
        object? shapes = null;
        object? tables = null;
        try
        {
            region = ((dynamic)document).Range(0, end);
            shapes = ((dynamic)region!).InlineShapes;
            tables = ((dynamic)region).Tables;
            return $"[0,{end}) shapes {(int)((dynamic)shapes!).Count} tables {(int)((dynamic)tables!).Count} text \""
                + Escaped((string?)((dynamic)region).Text ?? string.Empty) + "\"";
        }
        finally
        {
            ComObjects.Release(tables);
            ComObjects.Release(shapes);
            ComObjects.Release(region);
        }
    }

    internal static string Try<T>(Func<T> read)
    {
        try
        {
            return Convert.ToString(read(), CultureInfo.InvariantCulture) ?? string.Empty;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            return "(refused: 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim() + ")";
        }
    }

    internal static string Escaped(string text)
    {
        StringBuilder shown = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            _ = c < ' ' ? shown.Append("\\x").Append(((int)c).ToString("X2", CultureInfo.InvariantCulture)) : shown.Append(c);
        }

        return shown.ToString();
    }

    /// <summary>Everything in the document as one line: the whole text, the count of its objects, and its two markers.</summary>
    internal static string Whole(object document)
    {
        object? content = null;
        object? shapes = null;
        object? tables = null;
        object? floating = null;
        try
        {
            content = ((dynamic)document).Content;
            shapes = ((dynamic)content!).InlineShapes;
            tables = ((dynamic)content).Tables;
            floating = ((dynamic)document).Shapes;
            return $"shapes {(int)((dynamic)shapes!).Count} tables {(int)((dynamic)tables!).Count} floating {(int)((dynamic)floating!).Count} "
                + $"draft ends {ComposeDocument.FindDraftEnd(document)} signature \"{Escaped(ComposeDocument.ReadSignatureText(document))}\" text \""
                + Escaped((string?)((dynamic)content).Text ?? string.Empty) + "\"";
        }
        finally
        {
            ComObjects.Release(floating);
            ComObjects.Release(tables);
            ComObjects.Release(shapes);
            ComObjects.Release(content);
        }
    }

    /// <summary>
    /// Everything that a reading of the draft could change: the text and what stands in it, whether it counts as changed, the
    /// selection, the windows and the clipboard.
    /// </summary>
    internal static string State(object item, object document)
    {
        object? application = null;
        object? selection = null;
        try
        {
            // The document's own window is refused in a mail.
            application = ((dynamic)document).Application;
            selection = ((dynamic)application!).Selection;
            return Whole(document) + $" item saved {(bool)((dynamic)item).Saved} selection {(int)((dynamic)selection!).Start}-{(int)((dynamic)selection).End}"
                + $" windows {ComposeSurface.CountUserVisibleWindows()} clipboard {GetClipboardSequenceNumber()}";
        }
        finally
        {
            ComObjects.Release(selection);
            ComObjects.Release(application);
        }
    }

    [DllImport("user32.dll")]
    private static extern uint GetClipboardSequenceNumber();

    /// <summary>Attaches a file to the draft, as Insert &gt; Attach File does.</summary>
    internal static void Attach(object item, string path)
    {
        object? attachments = null;
        object? added = null;
        try
        {
            attachments = ((dynamic)item).Attachments;
            added = ((dynamic)attachments!).Add(path);
        }
        finally
        {
            ComObjects.Release(added);
            ComObjects.Release(attachments);
        }
    }

    /// <summary>Deletes the document's first floating drawing.</summary>
    internal static void DeleteFloating(object document)
    {
        object? shapes = null;
        object? shape = null;
        try
        {
            shapes = ((dynamic)document).Shapes;
            shape = ((dynamic)shapes!)[1];
            ((dynamic)shape!).Delete();
        }
        finally
        {
            ComObjects.Release(shape);
            ComObjects.Release(shapes);
        }
    }

    /// <summary>Selects <c>[start, end)</c>, as a person's mouse would.</summary>
    internal static void Select(object document, int start, int end)
    {
        object? range = null;
        try
        {
            range = ((dynamic)document).Range(start, end);
            ((dynamic)range!).Select();
        }
        finally
        {
            ComObjects.Release(range);
        }
    }

    /// <summary>Where <paramref name="sought"/> stands in the document, by Word's own positions; fails when it does not.</summary>
    internal static (int Start, int End) Find(object document, string sought)
    {
        object? range = null;
        object? find = null;
        try
        {
            range = ((dynamic)document).Content;
            find = ((dynamic)range!).Find;
            if (!(bool)((dynamic)find!).Execute(sought))
            {
                throw new InvalidOperationException("The draft does not hold the text \"" + sought + "\".");
            }

            return ((int)((dynamic)range).Start, (int)((dynamic)range).End);
        }
        finally
        {
            ComObjects.Release(find);
            ComObjects.Release(range);
        }
    }
}
