// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What stands in a drawing that Word makes of a part of a mail (<c>Range.EnhMetaFileBits</c>): an enhanced metafile, one
    /// record after another. Pure.
    /// </summary>
    internal static class WordDrawing
    {
        /// <summary>
        /// Whether this is not the picture, but the sign that Word draws in the place of a linked picture it did not get: four
        /// lines around a small red cross, with "The linked image cannot be displayed" behind the cross where there is room.
        /// Of a picture it has, Word draws one bitmap over the whole of its place, and no line.
        /// <para>
        /// Read on Office LTSC 2021 and 2024, 2026-12-30. The words are in the language of Office, and nothing tells how large
        /// a point is on this screen, so what counts is how much of the frame the bitmap fills: the cross 8 % at most, at
        /// sizes from 16 to 600 pixels.
        /// </para>
        /// </summary>
        internal static bool IsSignForAMissingPicture(byte[] metafile)
        {
            const int kindOfLine = 87; // EMR_POLYLINE16
            const int kindOfBitmap = 81; // EMR_STRETCHDIBITS
            const int smallest = 8;
            var frame = new Box();
            var bitmaps = new Box();
            int size;
            for (int at = 0; at <= metafile.Length - smallest; at += size)
            {
                int kind = BitConverter.ToInt32(metafile, at);
                size = BitConverter.ToInt32(metafile, at + 4);
                if (size < smallest || size > metafile.Length - at)
                    break;
                if (kind == kindOfLine)
                    frame.Add(metafile, at, size);
                else if (kind == kindOfBitmap)
                    bitmaps.Add(metafile, at, size);
            }

            return frame.Area > 0 && bitmaps.Area * 2 < frame.Area;
        }

        /// <summary>The box around some of the records, each of which begins with its own, in dots.</summary>
        private sealed class Box
        {
            private int _left = int.MaxValue;
            private int _top = int.MaxValue;
            private int _right = int.MinValue;
            private int _bottom = int.MinValue;

            internal double Area
            {
                get { return _right < _left || _bottom < _top ? 0 : (_right - (double)_left + 1) * (_bottom - (double)_top + 1); }
            }

            internal void Add(byte[] metafile, int at, int size)
            {
                const int withBox = 24;
                if (size < withBox)
                    return;
                _left = Math.Min(_left, BitConverter.ToInt32(metafile, at + 8));
                _top = Math.Min(_top, BitConverter.ToInt32(metafile, at + 12));
                _right = Math.Max(_right, BitConverter.ToInt32(metafile, at + 16));
                _bottom = Math.Max(_bottom, BitConverter.ToInt32(metafile, at + 20));
            }
        }
    }
}
