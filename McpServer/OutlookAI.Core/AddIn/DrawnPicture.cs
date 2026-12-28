using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A picture drawn anew for Claude.</summary>
    public sealed class DrawnPicture
    {
        /// <param name="file">The new file.</param>
        /// <param name="mediaType">Its kind: image/png or image/jpeg.</param>
        /// <param name="width">Its width in pixels.</param>
        /// <param name="height">Its height in pixels.</param>
        /// <param name="pages">How many pages the original has; only the first is drawn.</param>
        public DrawnPicture(byte[] file, string mediaType, int width, int height, int pages)
        {
            File = file;
            MediaType = mediaType;
            Width = width;
            Height = height;
            Pages = pages;
        }

        /// <summary>The new file.</summary>
        public byte[] File { get; }

        /// <summary>Its kind: image/png or image/jpeg.</summary>
        public string MediaType { get; }

        /// <summary>Its width in pixels.</summary>
        public int Width { get; }

        /// <summary>Its height in pixels.</summary>
        public int Height { get; }

        /// <summary>How many pages the original has; only the first is drawn.</summary>
        public int Pages { get; }
    }

    /// <summary>
    /// The part of a picture that shows, in parts of its width and height from 0 to 1, as Word keeps it: how much is cut off
    /// at each side. A side that has room added to it, which Word writes as less than nothing, is not cut.
    /// </summary>
    public readonly struct VisiblePart
    {
        /// <summary>The whole picture.</summary>
        public static readonly VisiblePart All = new VisiblePart(0, 0, 0, 0);

        private readonly double _right;
        private readonly double _bottom;

        /// <param name="left">What is cut off at the left, from 0 to 1.</param>
        /// <param name="top">What is cut off at the top.</param>
        /// <param name="right">What is cut off at the right.</param>
        /// <param name="bottom">What is cut off at the bottom.</param>
        public VisiblePart(double left, double top, double right, double bottom)
        {
            Left = Part(left);
            Top = Part(top);
            _right = Part(right);
            _bottom = Part(bottom);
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

        private static double Part(double value)
        {
            return double.IsNaN(value) ? 0 : Math.Min(1, Math.Max(0, value));
        }
    }
}
