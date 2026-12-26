using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Finds the objects of a draft region in a Word document the caller holds. Late-bound, like
    /// <see cref="ComposeDocument"/>, and read only. A read that fails is thrown to the caller, never answered as "there
    /// is none": a write must not take a draft it could not look into for one without objects.
    /// </summary>
    internal static class DraftObjectScan
    {
        /// <summary>
        /// The objects in <c>[0, regionEnd)</c>, arranged (<see cref="DraftObject.Arrange"/>).
        /// <paramref name="tables"/> false leaves out a table that holds no other object.
        /// </summary>
        public static IReadOnlyList<DraftObject> Find(object document, int regionEnd, bool tables)
        {
            List<DraftObject> found = new List<DraftObject>();
            if (regionEnd <= 0)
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
                region = doc.Range(0, regionEnd);
                shapes = ((dynamic)region!).InlineShapes;
                int shapeCount = (int)((dynamic)shapes!).Count;
                for (int i = 1; i <= shapeCount; i++)
                {
                    object? shape = null;
                    try
                    {
                        shape = ((dynamic)shapes)[i];
                        (int start, int end) = SpanOf(shape!);
                        found.Add(new DraftObject(KindOf((int)((dynamic)shape!).Type), start, end));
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
                                found.Add(new DraftObject(found[s].Kind, start, end));
                                break;
                            }
                        }
                    }
                }

                int others = found.Count;
                tableList = ((dynamic)region).Tables;
                int tableCount = (int)((dynamic)tableList!).Count;
                for (int i = 1; i <= tableCount; i++)
                {
                    object? table = null;
                    try
                    {
                        table = ((dynamic)tableList)[i];
                        (int start, int end) = SpanOf(table!);
                        bool holdsAnother = false;
                        for (int o = 0; o < others; o++)
                        {
                            holdsAnother |= found[o].Start < end && start < found[o].End;
                        }

                        if (tables || holdsAnother)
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
                ComObjects.Release(fields);
                ComObjects.Release(tableList);
                ComObjects.Release(shapes);
                ComObjects.Release(region);
            }

            return DraftObject.Arrange(found);
        }

        /// <summary>
        /// How many floating drawings are anchored in <c>[0, regionEnd)</c>. One stands in no place of the text, so the
        /// text around it cannot be told from its anchor.
        /// </summary>
        public static int CountFloating(object document, int regionEnd)
        {
            if (regionEnd <= 0)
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

                region = doc.Range(0, regionEnd);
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
        /// Deletes the tables of <c>[0, regionEnd)</c> that hold no other object, last first, and returns how many.
        /// Clearing a range that is exactly a table empties its cells and leaves the table.
        /// </summary>
        public static int DeletePlainTables(object document, int regionEnd)
        {
            IReadOnlyList<DraftObject> kept = Find(document, regionEnd, tables: false);
            dynamic doc = document;
            object? region = null;
            object? tableList = null;
            int deleted = 0;
            try
            {
                region = doc.Range(0, regionEnd);
                tableList = ((dynamic)region!).Tables;
                for (int i = (int)((dynamic)tableList!).Count; i >= 1; i--)
                {
                    object? table = null;
                    try
                    {
                        table = ((dynamic)tableList)[i];
                        (int start, int end) = SpanOf(table!);
                        bool keep = false;
                        foreach (DraftObject o in kept)
                        {
                            keep |= o.Start < end && start < o.End;
                        }

                        if (!keep)
                        {
                            ((dynamic)table!).Delete();
                            deleted++;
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
                ComObjects.Release(tableList);
                ComObjects.Release(region);
            }

            return deleted;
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

        private static (int Start, int End) SpanOf(object shapeOrTable)
        {
            object? range = null;
            try
            {
                range = ((dynamic)shapeOrTable).Range;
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
