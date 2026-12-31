// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// How a draft shows a picture: which part of it, and how that part is turned. The part is in the picture as it is
    /// stored, before the turning, from 0 to 1 at each side; Word keeps it so, measured on Office LTSC 2024 on 2026-12-28.
    /// A side that has room added to it, which Word writes as less than nothing, is not cut.
    /// </summary>
    public readonly struct PictureView
    {
        /// <summary>All of it, turned as the note in the file says that the camera was held.</summary>
        public static readonly PictureView Whole = new PictureView(0, 0, 0, 0);

        private readonly double _right;
        private readonly double _bottom;
        private readonly bool _turnedByWord;

        /// <summary>A part of a picture that is turned as its own file says.</summary>
        /// <param name="left">What is cut off at the left, from 0 to 1.</param>
        /// <param name="top">What is cut off at the top.</param>
        /// <param name="right">What is cut off at the right.</param>
        /// <param name="bottom">What is cut off at the bottom.</param>
        public PictureView(double left, double top, double right, double bottom)
        {
            Left = Part(left);
            Top = Part(top);
            _right = Part(right);
            _bottom = Part(bottom);
            _turnedByWord = false;
            Quarters = 0;
            Mirrored = false;
        }

        private PictureView(PictureView part, double degrees, bool mirrored)
        {
            this = part;
            _turnedByWord = true;
            Quarters = (int)((Math.Round(degrees / 90) % 4 + 4) % 4);
            Mirrored = mirrored;
        }

        /// <summary>Where it begins, from the left.</summary>
        public double Left { get; }

        /// <summary>Where it begins, from the top.</summary>
        public double Top { get; }

        /// <summary>How wide it is.</summary>
        public double Width
        {
            get { return Math.Max(0, 1 - Left - _right); }
        }

        /// <summary>How high it is.</summary>
        public double Height
        {
            get { return Math.Max(0, 1 - Top - _bottom); }
        }

        /// <summary>Whether <see cref="Quarters"/> and <see cref="Mirrored"/> hold, and not what the picture's file says.</summary>
        internal bool TurnedByWord
        {
            get { return _turnedByWord; }
        }

        /// <summary>How many quarters it is turned, clockwise.</summary>
        internal int Quarters { get; }

        /// <summary>Whether left and right are changed over, before it is turned.</summary>
        internal bool Mirrored { get; }

        /// <summary>
        /// This part, turned as Word says. A picture that hangs a little is shown straight: that reads better, and nothing of
        /// it is lost.
        /// </summary>
        /// <param name="degrees">Clockwise.</param>
        /// <param name="mirrored">Whether left and right are changed over first.</param>
        internal PictureView Turned(double degrees, bool mirrored)
        {
            return new PictureView(this, degrees, mirrored);
        }

        /// <summary>
        /// The part of a drawing that Word made of something in the draft, a metafile, in which there is anything: Word draws
        /// it on a sheet as wide as the page.
        /// </summary>
        internal static PictureView Drawn(byte[] metafile)
        {
            // The header of an enhanced metafile: the box around what is drawn in it, in dots, at 8; the sheet in hundredths
            // of a millimetre at 24; and the device it was made for, in dots at 72 and in millimetres at 80.
            const int header = 88;
            if (metafile.Length < header || At(0) != 1)
                return Whole;
            double across = At(80) * 100.0 / Math.Max(1, At(72));
            double down = At(84) * 100.0 / Math.Max(1, At(76));
            double width = At(32) - (double)At(24);
            double height = At(36) - (double)At(28);
            if (At(16) <= At(8) || At(20) <= At(12) || width <= 0 || height <= 0)
                return Whole;
            return new PictureView(
                ((At(8) * across) - At(24)) / width, ((At(12) * down) - At(28)) / height,
                (At(32) - ((At(16) + 1) * across)) / width, (At(36) - ((At(20) + 1) * down)) / height);

            int At(int offset) => BitConverter.ToInt32(metafile, offset);
        }

        /// <summary>The same for two that show the same.</summary>
        internal string Key
        {
            get
            {
                return string.Format(
                    CultureInfo.InvariantCulture, "{0:R} {1:R} {2:R} {3:R} {4}{5}", Left, Top, _right, _bottom,
                    _turnedByWord ? Quarters.ToString(CultureInfo.InvariantCulture) : "", Mirrored ? "m" : "");
            }
        }

        private static double Part(double value)
        {
            return double.IsNaN(value) ? 0 : Math.Min(1, Math.Max(0, value));
        }
    }
}
