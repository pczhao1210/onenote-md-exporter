using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    internal static class ImageValidationHelper
    {
        private static readonly HashSet<string> SupportedExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".bmp", ".emf", ".gif", ".jpeg", ".jpg", ".png", ".tif", ".tiff", ".wmf"
        };

        public static bool TryValidate(string filePath, out string error)
            => TryValidate(filePath, out error, out _);

        public static bool TryValidate(string filePath, out string error, out bool possiblePlaceholder)
        {
            error = null;
            possiblePlaceholder = false;
            if (!SupportedExtensions.Contains(Path.GetExtension(filePath)))
                return true;

            try
            {
                using var image = Image.FromFile(filePath, false);
                if (image.Width <= 1 || image.Height <= 1)
                {
                    possiblePlaceholder = true;
                    error = $"The extracted image has degenerate dimensions ({image.Width}x{image.Height}).";
                    return false;
                }

                var thumbnailWidth = Math.Min(32, image.Width);
                var thumbnailHeight = Math.Min(32, image.Height);
                var hasVisiblePixel = false;
                var frames = image.RawFormat.Guid == ImageFormat.Gif.Guid
                    ? image.GetFrameCount(FrameDimension.Time) : 1;
                for (var frame = 0; frame < frames; frame++)
                {
                    if (frame > 0) image.SelectActiveFrame(FrameDimension.Time, frame);
                    using var thumbnail = new Bitmap(image, new Size(thumbnailWidth, thumbnailHeight));
                    int minAlpha = 255, maxAlpha = 0;
                    for (var y = 0; y < thumbnail.Height; y++)
                    {
                        for (var x = 0; x < thumbnail.Width; x++)
                        {
                            var pixel = thumbnail.GetPixel(x, y);
                            minAlpha = Math.Min(minAlpha, pixel.A);
                            maxAlpha = Math.Max(maxAlpha, pixel.A);
                            if (pixel.A <= 8) continue;
                            hasVisiblePixel = true;
                            if (pixel.R < 250 || pixel.G < 250 || pixel.B < 250)
                                return true;
                        }
                    }
                    // White artwork on transparency is visible against a dark background.
                    if (frames > 1 && maxAlpha - minAlpha > 64) return true;
                }

                possiblePlaceholder = true;
                error = hasVisiblePixel ? "The extracted image is blank or entirely white."
                                        : "The extracted image is fully transparent.";
                return false;
            }
            catch (Exception ex) when (
                ex is ArgumentException
                or ExternalException
                or IOException
                or OutOfMemoryException
                or UnauthorizedAccessException)
            {
                error = $"The extracted image cannot be decoded: {ex.Message}";
                return false;
            }
        }

        /// <summary>
        /// Returns the largest mean grey difference of 16-pixel blocks after scaling the larger image
        /// to the smaller one, or null when the images cannot be compared reliably.
        /// </summary>
        public static double? Difference(string first, string second)
        {
            try
            {
                using var a = Image.FromFile(first, false);
                using var b = Image.FromFile(second, false);
                var (large, small) = (long)a.Width * a.Height >= (long)b.Width * b.Height ? (a, b) : (b, a);
                long cross1 = (long)a.Width * b.Height, cross2 = (long)b.Width * a.Height;
                if (small.Width < 16 || small.Height < 16 || (long)large.Width * large.Height > 25_000_000 ||
                    small.Width * 2 < large.Width || small.Height * 2 < large.Height ||
                    Math.Abs(cross1 - cross2) > 0.02 * Math.Max(cross1, cross2))
                    return null;
                var x = Grey(large, small.Width, small.Height);
                var y = Grey(small, small.Width, small.Height);
                var worst = 0.0;
                for (var top = 0; top < small.Height; top += 16)
                {
                    for (var left = 0; left < small.Width; left += 16)
                    {
                        long sum = 0, count = 0;
                        for (var row = top; row < Math.Min(top + 16, small.Height); row++)
                        {
                            for (var column = left; column < Math.Min(left + 16, small.Width); column++, count++)
                            {
                                var i = row * small.Width + column;
                                sum += Math.Abs(x[i] - y[i]);
                            }
                        }
                        worst = Math.Max(worst, (double)sum / count);
                    }
                }
                return worst;
            }
            catch (Exception ex) when (
                ex is ArgumentException
                or ExternalException
                or IOException
                or OutOfMemoryException
                or UnauthorizedAccessException)
            {
                return null;
            }
        }

        private static byte[] Grey(Image image, int width, int height)
        {
            using var bitmap = new Bitmap(width, height, PixelFormat.Format32bppArgb);
            using (var graphics = Graphics.FromImage(bitmap))
            using (var attributes = new ImageAttributes())
            {
                graphics.Clear(Color.White);
                graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                graphics.CompositingQuality = CompositingQuality.HighQuality;
                attributes.SetWrapMode(WrapMode.TileFlipXY);
                graphics.DrawImage(image, new Rectangle(0, 0, width, height), 0, 0, image.Width, image.Height,
                    GraphicsUnit.Pixel, attributes);
            }
            var data = bitmap.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[width * 4];
                var grey = new byte[width * height];
                for (var y = 0; y < height; y++)
                {
                    Marshal.Copy(data.Scan0 + y * data.Stride, row, 0, row.Length);
                    for (var x = 0; x < width; x++)
                        grey[y * width + x] = (byte)((row[x * 4 + 2] * 299 + row[x * 4 + 1] * 587 + row[x * 4] * 114) / 1000);
                }
                return grey;
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }
    }
}
