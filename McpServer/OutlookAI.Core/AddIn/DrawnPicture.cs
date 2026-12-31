// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
}
