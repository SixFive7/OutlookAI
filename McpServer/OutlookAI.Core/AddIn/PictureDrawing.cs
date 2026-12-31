// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// The linked copy in the test project compiles it for .NET 11 (System.Drawing.Common); Core itself has it for the add-in only.
#if NETFRAMEWORK || OUTLOOKAI_PICTURE_TESTS
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Draws a picture anew for Claude, with Windows' own GDI+: only the part that shows in the draft, not larger than
    /// <see cref="LongestSide"/>, and with nothing of the file but the colours. So what was cropped away, where a photo was
    /// taken and with which camera never leave the PC.
    /// </summary>
    public static class PictureDrawing
    {
        /// <summary>The longest side Claude looks at; Anthropic makes a larger picture smaller itself.</summary>
        public const int LongestSide = 1568;

        private const long JpegQuality = 85;

        /// <summary>
        /// The most pixels that are unpacked, at four bytes each: a 32-bit Outlook has little room, and a small file can
        /// claim to be a huge picture.
        /// </summary>
        private static readonly long MostPixels = IntPtr.Size == 4 ? 64000000 : 250000000;

        /// <summary>A PNG of a drawing this much larger than its JPEG goes as JPEG.</summary>
        private const int MuchLarger = 3;

        private const int WorthChoosing = 200 * 1024;

        private const int OrientationTag = 0x0112;

        private static readonly RotateFlipType[] Quarters =
        {
            RotateFlipType.RotateNoneFlipNone, RotateFlipType.Rotate90FlipNone, RotateFlipType.Rotate180FlipNone, RotateFlipType.Rotate270FlipNone,
        };

        /// <summary>Draws it, or returns null when Windows cannot: another kind of picture, a damaged one or a huge one.</summary>
        /// <param name="source">The file of the picture.</param>
        /// <param name="view">Which part of it shows, and how that is turned.</param>
        public static DrawnPicture? Draw(ContentSource source, PictureView view)
        {
            try
            {
                using (Stream stream = source.Open())
                using (Image image = Image.FromStream(stream, useEmbeddedColorManagement: false, validateImageData: false))
                    return Draw(image, view);
            }
            catch (Exception ex) when (ex is ArgumentException || ex is ExternalException || ex is OutOfMemoryException || ex is InvalidOperationException)
            {
                // What GDI+ says about a file it cannot read, out of memory for a damaged one among them.
                return null;
            }
        }

        private static DrawnPicture? Draw(Image image, PictureView view)
        {
            if ((long)image.Width * image.Height > MostPixels)
                return null;
            int pages = image.RawFormat.Guid == ImageFormat.Tiff.Guid ? image.GetFrameCount(FrameDimension.Page) : 1;
            bool photo = image.RawFormat.Guid == ImageFormat.Jpeg.Guid;

            // Word took over what the file says about it when the picture was put in, and it may have been turned since.
            RotateFlipType turn = view.TurnedByWord ? RotateFlipType.RotateNoneFlipNone : Turn(image);
            if (turn != RotateFlipType.RotateNoneFlipNone)
                image.RotateFlip(turn);

            // A drawing in lines need not begin at nought.
            GraphicsUnit unit = GraphicsUnit.Pixel;
            RectangleF whole = image.GetBounds(ref unit);
            var part = new RectangleF(
                (float)(whole.X + (view.Left * whole.Width)), (float)(whole.Y + (view.Top * whole.Height)),
                (float)Math.Max(1, view.Width * whole.Width), (float)Math.Max(1, view.Height * whole.Height));
            double scale = Math.Min(1, LongestSide / (double)Math.Max(part.Width, part.Height));
            int width = Math.Max(1, (int)Math.Round(part.Width * scale));
            int height = Math.Max(1, (int)Math.Round(part.Height * scale));
            using (var drawn = new Bitmap(width, height, PixelFormat.Format32bppArgb))
            {
                using (Graphics graphics = Graphics.FromImage(drawn))
                using (var edges = new ImageAttributes())
                {
                    // A drawing in lines has no ground of its own, and black lines on nothing are read as black on black.
                    if (image is Metafile)
                        graphics.Clear(Color.White);
                    graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    graphics.SmoothingMode = SmoothingMode.HighQuality;
                    edges.SetWrapMode(WrapMode.TileFlipXY);
                    graphics.DrawImage(
                        image, new Rectangle(0, 0, width, height), part.X, part.Y, part.Width, part.Height, unit, edges);
                }

                if (view.Mirrored)
                    drawn.RotateFlip(RotateFlipType.RotateNoneFlipX);
                drawn.RotateFlip(Quarters[view.Quarters]);
                return Encode(drawn, photo, pages);
            }
        }

        /// <summary>PNG for a drawing and for one that shows what is behind it, JPEG for a photo.</summary>
        private static DrawnPicture Encode(Bitmap drawn, bool photo, int pages)
        {
            bool seeThrough = !photo && IsSeeThrough(drawn);
            byte[]? png = null;
            if (!photo)
            {
                png = Save(drawn, ImageFormat.Png.Guid, null);
                if (seeThrough || png.Length < WorthChoosing)
                    return new DrawnPicture(png, "image/png", drawn.Width, drawn.Height, pages);
            }

            byte[] jpeg;
            using (Bitmap opaque = drawn.Clone(new Rectangle(0, 0, drawn.Width, drawn.Height), PixelFormat.Format24bppRgb))
            using (var quality = new EncoderParameters(1))
            {
                quality.Param[0] = new EncoderParameter(Encoder.Quality, JpegQuality);
                jpeg = Save(opaque, ImageFormat.Jpeg.Guid, quality);
            }

            return png == null || png.Length / MuchLarger > jpeg.Length
                ? new DrawnPicture(jpeg, "image/jpeg", drawn.Width, drawn.Height, pages)
                : new DrawnPicture(png, "image/png", drawn.Width, drawn.Height, pages);
        }

        private static byte[] Save(Image image, Guid format, EncoderParameters? how)
        {
            foreach (ImageCodecInfo codec in ImageCodecInfo.GetImageEncoders())
            {
                if (codec.FormatID != format)
                    continue;
                using (var file = new MemoryStream())
                {
                    image.Save(file, codec, how);
                    return file.ToArray();
                }
            }

            throw new InvalidOperationException("Windows has no encoder for this kind of picture.");
        }

        private static bool IsSeeThrough(Bitmap picture)
        {
            BitmapData pixels = picture.LockBits(new Rectangle(0, 0, picture.Width, picture.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[picture.Width * 4];
                for (int y = 0; y < picture.Height; y++)
                {
                    Marshal.Copy(pixels.Scan0 + (y * pixels.Stride), row, 0, row.Length);
                    for (int i = 3; i < row.Length; i += 4)
                    {
                        if (row[i] != 255)
                            return true;
                    }
                }

                return false;
            }
            finally
            {
                picture.UnlockBits(pixels);
            }
        }

        /// <summary>How a camera was held is a note in the file, which does not go along, so the picture is turned.</summary>
        private static RotateFlipType Turn(Image image)
        {
            if (Array.IndexOf(image.PropertyIdList, OrientationTag) < 0)
                return RotateFlipType.RotateNoneFlipNone;
            byte[]? value = image.GetPropertyItem(OrientationTag)?.Value;
            switch (value == null || value.Length < 2 ? 1 : BitConverter.ToUInt16(value, 0))
            {
                case 2: return RotateFlipType.RotateNoneFlipX;
                case 3: return RotateFlipType.Rotate180FlipNone;
                case 4: return RotateFlipType.Rotate180FlipX;
                case 5: return RotateFlipType.Rotate90FlipX;
                case 6: return RotateFlipType.Rotate90FlipNone;
                case 7: return RotateFlipType.Rotate270FlipX;
                case 8: return RotateFlipType.Rotate270FlipNone;
                default: return RotateFlipType.RotateNoneFlipNone;
            }
        }
    }
}
#endif
