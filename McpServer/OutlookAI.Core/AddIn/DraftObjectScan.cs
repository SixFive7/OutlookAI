using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What stands in a region of a draft that text cannot hold, or why Outlook did not say.</summary>
    internal sealed class DraftLook
    {
        private DraftLook(IReadOnlyList<DraftObject> objects, int floating, string? failure)
        {
            Objects = objects;
            Floating = floating;
            Failure = failure;
        }

        /// <summary>The objects in the line of text, arranged (<see cref="DraftObject.Arrange"/>).</summary>
        public IReadOnlyList<DraftObject> Objects { get; }

        /// <summary>
        /// How many floating drawings are anchored in the region. One stands in no place of the text, so the text around it
        /// cannot be told from its anchor.
        /// </summary>
        public int Floating { get; }

        /// <summary>The failed call, when Outlook did not say what the region holds; null when it did.</summary>
        public string? Failure { get; }

        /// <summary>
        /// Looks into the draft of <paramref name="document"/>, which ends at <paramref name="end"/>, or with
        /// <paramref name="selectionStart"/> into what is selected in it. A read that fails is never taken for "there is
        /// none": the region's own XML then decides, which shows plainly whether it is nothing but text, and when it is not,
        /// or does not come either, the failure is the answer.
        /// </summary>
        public static DraftLook At(object document, int end, int? selectionStart = null)
        {
            int start = selectionStart ?? 0;
            try
            {
                return new DraftLook(
                    DraftObjectScan.Find(document, start, end, selected: selectionStart != null),
                    DraftObjectScan.CountFloating(document, start, end), null);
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
        /// cells. In the draft as a whole every table counts, one that runs on into the mail below as well.
        /// </summary>
        public static IReadOnlyList<DraftObject> Find(object document, int regionStart, int regionEnd, bool selected)
        {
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
            object? equations = null;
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

                equations = ((dynamic)region).OMaths;
                int equationCount = (int)((dynamic)equations!).Count;
                for (int i = 1; i <= equationCount; i++)
                {
                    object? equation = null;
                    try
                    {
                        equation = ((dynamic)equations)[i];
                        (int start, int end) = SpanOf(equation!);
                        found.Add(new DraftObject(DraftObjectKind.Equation, start, end));
                    }
                    finally
                    {
                        ComObjects.Release(equation);
                    }
                }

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
            }
            finally
            {
                ComObjects.Release(equations);
                ComObjects.Release(fields);
                ComObjects.Release(tableList);
                ComObjects.Release(shapes);
                ComObjects.Release(region);
            }

            return DraftObject.Arrange(found);
        }

        /// <summary>How many floating drawings are anchored in <c>[regionStart, regionEnd)</c>.</summary>
        public static int CountFloating(object document, int regionStart, int regionEnd)
        {
            if (regionEnd <= regionStart)
            {
                return 0;
            }

            dynamic doc = document;
            object? all = null;
            object? region = null;
            object? anchored = null;
            try
            {
                all = doc.Shapes;
                if ((int)((dynamic)all!).Count == 0)
                {
                    return 0;
                }

                region = doc.Range(regionStart, regionEnd);
                anchored = ((dynamic)region!).ShapeRange;
                return (int)((dynamic)anchored!).Count;
            }
            finally
            {
                ComObjects.Release(anchored);
                ComObjects.Release(region);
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
        /// empties its cells and leaves the table. The answer is how many inline shapes went with it, itself included.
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
                int count = (int)((dynamic)shapes!).Count;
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
