// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A picture drawn anew for Claude.</summary>
    public sealed class DrawnPicture
    {
        public DrawnPicture(byte[] file, string mediaType, int width, int height, int pages)
        {
            File = file;
            MediaType = mediaType;
            Width = width;
            Height = height;
            Pages = pages;
        }

        public byte[] File { get; }

        /// <summary>image/png or image/jpeg.</summary>
        public string MediaType { get; }

        /// <summary>In pixels.</summary>
        public int Width { get; }

        /// <summary>In pixels.</summary>
        public int Height { get; }

        /// <summary>How many pages the original has; only the first is drawn.</summary>
        public int Pages { get; }
    }
}
