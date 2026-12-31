// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What stands in a region of a draft that text cannot hold, or why Outlook did not say.</summary>
    internal sealed class DraftLook
    {
        private DraftLook(IReadOnlyList<DraftObject> objects, int unplaced, string? failure)
        {
            Objects = objects;
            Unplaced = unplaced;
            Failure = failure;
        }

        /// <summary>The objects in the text and beside it, arranged (<see cref="DraftObject.Arrange"/>).</summary>
        public IReadOnlyList<DraftObject> Objects { get; }

        /// <summary>
        /// How many drawings float beside the region's text without a position of their own in it, so that the text around them
        /// cannot be told from their anchors. None did on 2026-12-28.
        /// </summary>
        public int Unplaced { get; }

        /// <summary>The failed call, when Outlook did not say what the region holds; null when it did.</summary>
        public string? Failure { get; }

        /// <summary>
        /// Looks into the draft of <paramref name="document"/>, which ends at <paramref name="end"/>, or with
        /// <paramref name="selectionStart"/> into what is selected in it. A read that fails is never taken for "there is
        /// none": the region's own XML then decides, which shows plainly whether it is nothing but text, and when it is not,
        /// or does not come either, the failure is the answer. With <paramref name="links"/> a link that is no part of a line
        /// is an object too (<see cref="DraftObjectKind.Link"/>).
        /// </summary>
        public static DraftLook At(object document, int end, bool links, int? selectionStart = null)
        {
            int start = selectionStart ?? 0;
            try
            {
                IReadOnlyList<DraftObject> objects = DraftObjectScan.Find(document, start, end, selected: selectionStart != null, links, out int unplaced);
                return new DraftLook(objects, unplaced, null);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                IReadOnlyList<DraftObject> none = Array.Empty<DraftObject>();
                return new DraftLook(none, 0, DraftObjectScan.HoldsOnlyText(document, start, end) ? null : ComObjects.DescribeFailure(ex));
            }
        }
    }

    /// <summary>
    /// Finds the objects of a region in a Word document the caller holds. Late-bound, like <see cref="ComposeDocument"/>.
    /// A read that fails is thrown to the caller; <see cref="DraftLook"/> is what decides about it.
    /// </summary>
    internal static class DraftObjectScan
    {
        /// <summary>
        /// The objects in <c>[regionStart, regionEnd)</c>, arranged (<see cref="DraftObject.Arrange"/>). For what a person
        /// <paramref name="selected"/>, a table it lies inside of is not one of them: Word names it for a range in one of its
        /// cells. In the draft as a whole every table counts, one that runs on into the mail below as well. The
        /// <paramref name="links"/> that are no part of a line count for the pane, which writes only what differs; a writer
        /// that puts a whole new body in the draft puts its own links in it, and an old one is text that goes.
        /// </summary>
        public static IReadOnlyList<DraftObject> Find(object document, int regionStart, int regionEnd, bool selected, bool links) =>
            Find(document, regionStart, regionEnd, selected, links, out _);

        /// <summary>As the other; <paramref name="unplaced"/> is <see cref="DraftLook.Unplaced"/>.</summary>
        public static IReadOnlyList<DraftObject> Find(
            object document, int regionStart, int regionEnd, bool selected, bool links, out int unplaced)
        {
            unplaced = 0;
            List<DraftObject> found = new List<DraftObject>();
            if (regionEnd <= regionStart)
            {
                return found;
            }

            dynamic doc = document;
            object? region = null;
            object? shapes = null;
            object? tableList = null;
            object? fields = null;
            try
            {
                region = doc.Range(regionStart, regionEnd);
                shapes = ((dynamic)region!).InlineShapes;
                int shapeCount = (int)((dynamic)shapes!).Count;
                for (int i = 1; i <= shapeCount; i++)
                {
                    object? shape = null;
                    try
                    {
                        shape = ((dynamic)shapes)[i];
                        (int start, int end) = SpanOf(shape!);
                        found.Add(new DraftObject(KindOf((int)((dynamic)shape!).Type), start, end, SizeOf(shape!)));
                    }
                    finally
                    {
                        ComObjects.Release(shape);
                    }
                }

                if (shapeCount > 0)
                {
                    // An Office object, and a picture with a link on it, stands inside a field: the field's own marks and
                    // code go with it, or a write beside the picture would cut the field open.
                    fields = ((dynamic)region).Fields;
                    int fieldCount = (int)((dynamic)fields!).Count;
                    int plainShapes = found.Count;
                    for (int i = 1; i <= fieldCount; i++)
                    {
                        (int start, int end) = FieldSpan(fields, i);
                        for (int s = 0; s < plainShapes; s++)
                        {
                            if (found[s].Start < end && start < found[s].End)
                            {
                                found.Add(new DraftObject(found[s].Kind, start, end, found[s].Size));
                                break;
                            }
                        }
                    }
                }

                found.AddRange(EquationsIn(region!).Select(e => new DraftObject(DraftObjectKind.Equation, e.Start, e.End)));

                tableList = ((dynamic)region).Tables;
                int tableCount = (int)((dynamic)tableList!).Count;
                for (int i = 1; i <= tableCount; i++)
                {
                    object? table = null;
                    try
                    {
                        table = ((dynamic)tableList)[i];
                        (int start, int end) = SpanOf(table!);
                        if (!selected || start > regionStart || end < regionEnd || (start == regionStart && end == regionEnd))
                        {
                            found.Add(new DraftObject(DraftObjectKind.Table, start, end));
                        }
                    }
                    finally
                    {
                        ComObjects.Release(table);
                    }
                }

                unplaced = AddFloating(document, regionStart, regionEnd, found);
                if (links)
                {
                    // One in a table's cell, or around a picture, is part of that.
                    found.AddRange(DraftRegion.FieldsThatAreNoPartOfALine(document, regionStart, regionEnd)
                        .Where(f => !found.Any(o => o.Start <= f.Start && f.End <= o.End))
                        .Select(f => new DraftObject(DraftObjectKind.Link, f.Start, f.End)).ToList());
                }
            }
            finally
            {
                ComObjects.Release(fields);
                ComObjects.Release(tableList);
                ComObjects.Release(shapes);
                ComObjects.Release(region);
            }

            return DraftObject.Arrange(found);
        }

        /// <summary>
        /// Where the equations of <paramref name="region"/> stand, those in a table's cells with them. Word gives their text as
        /// the document's, and stores them in a mail as pictures.
        /// </summary>
        internal static IReadOnlyList<(int Start, int End)> EquationsIn(object region)
        {
            List<(int Start, int End)> found = new List<(int Start, int End)>();
            object? equations = null;
            try
            {
                equations = ((dynamic)region).OMaths;
                int count = (int)((dynamic)equations!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? equation = null;
                    try
                    {
                        equation = ((dynamic)equations)[i];
                        found.Add(SpanOf(equation!));
                    }
                    finally
                    {
                        ComObjects.Release(equation);
                    }
                }

                return found;
            }
            finally
            {
                ComObjects.Release(equations);
            }
        }

        /// <summary>
        /// Adds the drawings that are anchored in <c>[start, end)</c>, each at the position its anchor has for itself
        /// (<see cref="DraftObject.Beside"/>), and returns how many have none.
        /// </summary>
        private static int AddFloating(object document, int start, int end, List<DraftObject> found)
        {
            int unplaced = 0;
            _ = EachFloating(document, start, end, (shape, at) =>
            {
                if (ComposeDocument.RangeText(document, at, at + 1).Length > 0 || found.Any(o => o.Floats && o.Start == at))
                {
                    unplaced++;
                    return;
                }

                found.Add(DraftObject.Beside(KindOfFloating(shape), at, SizeOf(shape)));
            });
            return unplaced;
        }

        /// <summary>
        /// Goes over the drawings that float beside the text of <c>[start, end)</c>, each with the position of its anchor, and
        /// returns how many there are. The document is asked for them: a range's own list, <c>ShapeRange</c>, is empty in the
        /// document of a draft that is opened unseen, where <c>Shapes</c> has them all (Office LTSC 2024, 2026-12-29), and an
        /// update that went by it lost them.
        /// </summary>
        internal static int EachFloating(object document, int start, int end, Action<object, int>? look = null)
        {
            object? all = null;
            try
            {
                all = ((dynamic)document).Shapes;
                int count = (int)((dynamic)all!).Count;
                int found = 0;
                for (int i = 1; i <= count; i++)
                {
                    object? shape = null;
                    object? anchor = null;
                    try
                    {
                        shape = ((dynamic)all)[i];
                        anchor = ((dynamic)shape!).Anchor;
                        int at = (int)((dynamic)anchor!).Start;
                        if (at >= start && at < end)
                        {
                            found++;
                            look?.Invoke(shape!, at);
                        }
                    }
                    finally
                    {
                        ComObjects.Release(anchor);
                        ComObjects.Release(shape);
                    }
                }

                return found;
            }
            finally
            {
                ComObjects.Release(all);
            }
        }

        /// <summary>
        /// Whether <c>[regionStart, regionEnd)</c> is nothing but text, by the XML Word writes for it: no table, no drawing,
        /// no picture, no Office object and no equation. False when that cannot be read either.
        /// </summary>
        public static bool HoldsOnlyText(object document, int regionStart, int regionEnd)
        {
            dynamic doc = document;
            object? region = null;
            try
            {
                region = doc.Range(regionStart, regionEnd);
                string xml = (string?)((dynamic)region!).WordOpenXML ?? string.Empty;
                int start = xml.IndexOf("<w:body>", StringComparison.Ordinal);
                int end = xml.IndexOf("</w:body>", StringComparison.Ordinal);
                if (start < 0 || end < start)
                {
                    return false;
                }

                foreach (string mark in new[] { "<w:tbl>", "<w:drawing", "<w:pict", "<w:object", "<m:oMath" })
                {
                    if (xml.IndexOf(mark, start, end - start, StringComparison.Ordinal) >= 0)
                    {
                        return false;
                    }
                }

                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(region);
            }
        }

        /// <summary>
        /// Takes one object out of the document. A table goes by its own delete: clearing a range that is exactly a table
        /// empties its cells and leaves the table. The answer is how many shapes went with it, itself included.
        /// </summary>
        public static int Delete(object document, DraftObject found)
        {
            dynamic doc = document;
            object? range = null;
            object? shapes = null;
            object? tableList = null;
            object? table = null;
            try
            {
                range = doc.Range(found.Start, found.End);
                shapes = ((dynamic)range!).InlineShapes;
                int count = (int)((dynamic)shapes!).Count + EachFloating(document, found.Start, found.End);
                if (found.Kind != DraftObjectKind.Table)
                {
                    _ = ((dynamic)range).Delete();
                    return count;
                }

                tableList = ((dynamic)range).Tables;
                table = ((dynamic)tableList!)[1];
                ((dynamic)table!).Delete();
                return count;
            }
            finally
            {
                ComObjects.Release(shapes);
                ComObjects.Release(table);
                ComObjects.Release(tableList);
                ComObjects.Release(range);
            }
        }

        /// <summary>
        /// The kind of an inline shape of Word's type <paramref name="wordType"/> (<c>WdInlineShapeType</c>). Anything not
        /// known is a drawing: kept, whatever it is.
        /// </summary>
        internal static DraftObjectKind KindOf(int wordType)
        {
            switch (wordType)
            {
                case 1: // wdInlineShapeEmbeddedOLEObject
                case 2: // wdInlineShapeLinkedOLEObject
                case 5: // wdInlineShapeOLEControlObject
                    return DraftObjectKind.EmbeddedObject;
                case 3: // wdInlineShapePicture
                case 4: // wdInlineShapeLinkedPicture
                    return DraftObjectKind.Picture;
                case 12: // wdInlineShapeChart
                    return DraftObjectKind.Chart;
                default:
                    return DraftObjectKind.Drawing;
            }
        }

        /// <summary>
        /// The kind of a floating shape; a drawing where Word does not say. It says where the shape stands and how large it is in
        /// a draft opened unseen, and refuses its type there (0x80004005, 2026-12-29).
        /// </summary>
        private static DraftObjectKind KindOfFloating(object shape)
        {
            try
            {
                return KindOfFloating((int)((dynamic)shape).Type);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return DraftObjectKind.Drawing;
            }
        }

        /// <summary>
        /// The kind of a floating shape of Office's type <paramref name="officeType"/> (<c>MsoShapeType</c>), which numbers them
        /// otherwise than Word does its inline ones.
        /// </summary>
        internal static DraftObjectKind KindOfFloating(int officeType)
        {
            switch (officeType)
            {
                case 3: // msoChart
                    return DraftObjectKind.Chart;
                case 7: // msoEmbeddedOLEObject
                case 10: // msoLinkedOLEObject
                case 12: // msoOLEControlObject
                    return DraftObjectKind.EmbeddedObject;
                case 11: // msoLinkedPicture
                case 13: // msoPicture
                    return DraftObjectKind.Picture;
                default:
                    return DraftObjectKind.Drawing;
            }
        }

        /// <summary>The shape's size in pixels (<see cref="DraftObject.Size"/>). It only tells shapes apart, so Word may keep it.</summary>
        private static string SizeOf(object shape)
        {
            try
            {
                double width = (double)((dynamic)shape).Width;
                double height = (double)((dynamic)shape).Height;
                return width > 0 && height > 0 ? Pixels(width) + "x" + Pixels(height) : string.Empty;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return string.Empty;
            }

            static string Pixels(double points) => Math.Round(points * 96 / 72).ToString(CultureInfo.InvariantCulture);
        }

        private static (int Start, int End) SpanOf(object found)
        {
            object? range = null;
            try
            {
                range = ((dynamic)found).Range;
                return ((int)((dynamic)range!).Start, (int)((dynamic)range).End);
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        /// <summary>From the mark that opens the field to just past the one that closes it.</summary>
        private static (int Start, int End) FieldSpan(object fields, int index)
        {
            object? field = null;
            object? code = null;
            object? result = null;
            try
            {
                field = ((dynamic)fields)[index];
                code = ((dynamic)field!).Code;
                result = ((dynamic)field).Result;
                int start = (int)((dynamic)code!).Start - 1;
                int end = Math.Max((int)((dynamic)code).End, result == null ? 0 : (int)((dynamic)result).End) + 1;
                return (Math.Max(0, start), end);
            }
            finally
            {
                ComObjects.Release(result);
                ComObjects.Release(code);
                ComObjects.Release(field);
            }
        }
    }
}
