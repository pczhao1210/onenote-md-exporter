using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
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
            => TryValidate(filePath, out error, out possiblePlaceholder, out _);

        internal static bool TryValidate(string filePath, out string error, out bool possiblePlaceholder, out bool thumbnailSize)
        {
            thumbnailSize = false;
            error = null;
            possiblePlaceholder = false;
            if (!SupportedExtensions.Contains(Path.GetExtension(filePath)))
                return true;

            try
            {
                using var image = Image.FromFile(filePath, false);
                thumbnailSize = IsThumbnailSize(image.Width, image.Height);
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

        private static bool IsThumbnailSize(int width, int height)
            => width is >= 48 and <= 256 && height is >= 32 and <= 256;

        internal record FileImage(string Hash, string Path, int Count);
        internal record Pair(string Original, bool Upgrade);
        private record Sample(FileImage File, int Width, int Height, bool Gif, byte[] Rgb, byte[] Coarse);

        private static Sample SampleImage(FileImage file)
        {
            using var image = Image.FromFile(file.Path, false);
            if (image.Width < 16 || image.Height < 16 || (long)image.Width * image.Height > 25_000_000)
                return null;
            return new(file, image.Width, image.Height, image.RawFormat.Guid == ImageFormat.Gif.Guid,
                Pixels(image, 96, 48, true), Pixels(image, 12, 6, true));
        }

        private static double MeanError(byte[] a, byte[] b)
        {
            long sum = 0;
            for (int i = 0; i < a.Length; i++) sum += Math.Abs(a[i] - b[i]);
            return (double)sum / a.Length;
        }

        private static bool HasContrast(byte[] rgb)
        {
            for (int channel = 0; channel < 3; channel++)
            {
                double sum = 0, squares = 0, count = rgb.Length / 3;
                for (int i = channel; i < rgb.Length; i += 3)
                {
                    sum += rgb[i];
                    squares += rgb[i] * rgb[i];
                }
                if (squares / count - Math.Pow(sum / count, 2) >= 15 * 15) return true;
            }
            return false;
        }

        // A GIF can be published by OneNote as a still. Never replace the animation with that still.
        private static bool SameFirstFrame(Sample target, Sample source)
        {
            if (!target.Gif || source.Gif || target.Width != source.Width || target.Height != source.Height)
                return false;
            using var a = Image.FromFile(target.File.Path, false);
            using var b = Image.FromFile(source.File.Path, false);
            return Pixels(a, a.Width, a.Height, true).AsSpan().SequenceEqual(Pixels(b, b.Width, b.Height, true));
        }

        internal static Dictionary<string, Pair> Match(IList<FileImage> targets, IList<FileImage> originals)
        {
            var result = new Dictionary<string, Pair>();
            if (!OperatingSystem.IsWindows() || targets.Count == 0 || originals.Count == 0 ||
                (long)targets.Count * originals.Count > 2500) return result;
            try
            {
                var sources = originals.Select(SampleImage).Where(s => s != null).ToArray();
                var edges = new List<(Sample Target, Sample Source, double Score, bool Close, bool Upgrade)>();
                foreach (var t in targets.Select(SampleImage).Where(t => t != null))
                foreach (var s in sources)
                {
                    if (t.Gif || s.Gif)
                    {
                        if (SameFirstFrame(t, s)) edges.Add((t, s, 0, true, false));
                        continue;
                    }
                    var smaller = t.Width < s.Width && t.Height < s.Height &&
                        (long)t.Width * t.Height * 2 <= (long)s.Width * s.Height;
                    var score = MeanError(t.Rgb, s.Rgb);
                    if (smaller && IsThumbnailSize(t.Width, t.Height) && s.Width > 2 * t.Width)
                    {
                        // Word can stretch a thumbnail into a square. Require detail, coarse agreement
                        // and separation from competitors, not just a low average colour difference.
                        var close = score <= 23 && MeanError(t.Coarse, s.Coarse) <= 11 &&
                            HasContrast(t.Rgb) && HasContrast(s.Rgb);
                        edges.Add((t, s, score, close, true));
                    }
                    else if (score <= 15)
                    {
                        var strongReduction = score <= 1 && t.Width >= 256 && t.Height >= 256 &&
                            s.Width > t.Width * 2 && s.Height > t.Height * 2;
                        if (Difference(t.File.Path, s.File.Path, smaller && score <= 4, strongReduction) <= 10)
                            edges.Add((t, s, 0, true, smaller));
                    }
                }
                foreach (var edge in edges.Where(e => e.Close && e.Target.File.Count == e.Source.File.Count))
                {
                    if (edges.Any(other => other != edge && (edge.Target == other.Target || edge.Source == other.Source)
                        && (other.Score < edge.Score + 5 || edge.Score > 0.75 * other.Score))) continue;
                    result.Add(edge.Target.File.Hash, new(edge.Source.File.Hash, edge.Upgrade));
                }
            }
            catch (Exception ex) when (ex is ArgumentException or ExternalException or IOException
                or OutOfMemoryException or UnauthorizedAccessException)
            {
                Serilog.Log.Debug(ex, "Cannot verify image pairs.");
                result.Clear();
            }
            return result;
        }

        /// <summary>
        /// Returns the largest mean grey difference of 16-pixel blocks after scaling the larger image
        /// to the smaller one, or null when the images cannot be compared reliably.
        /// </summary>
        public static double? Difference(string first, string second) => Difference(first, second, false, false);

        private static double? Difference(string first, string second, bool verifiedResize, bool strongReduction)
        {
            try
            {
                using var a = Image.FromFile(first, false);
                using var b = Image.FromFile(second, false);
                var (large, small) = (long)a.Width * a.Height >= (long)b.Width * b.Height ? (a, b) : (b, a);
                long cross1 = (long)a.Width * b.Height, cross2 = (long)b.Width * a.Height;
                if (small.Width < 16 || small.Height < 16 || (long)large.Width * large.Height > 25_000_000 ||
                    !verifiedResize && (small.Width * 2 < large.Width || small.Height * 2 < large.Height ||
                    Math.Abs(cross1 - cross2) > 0.02 * Math.Max(cross1, cross2)))
                    return null;
                // Under strong reduction the two resamplers disagree at sharp edges. Compare
                // two-pixel cells, still checking every 16x16 region against the same limit.
                var scale = strongReduction ? 2 : 1;
                var width = (small.Width + scale - 1) / scale;
                var height = (small.Height + scale - 1) / scale;
                var block = 16 / scale;
                var x = Pixels(large, width, height, false);
                var y = Pixels(small, width, height, false);
                var worst = 0.0;
                for (var top = 0; top < height; top += block)
                {
                    for (var left = 0; left < width; left += block)
                    {
                        long sum = 0, count = 0;
                        for (var row = top; row < Math.Min(top + block, height); row++)
                        {
                            for (var column = left; column < Math.Min(left + block, width); column++, count++)
                            {
                                var i = row * width + column;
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

        private static byte[] Pixels(Image image, int width, int height, bool colour)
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
                var pixels = new byte[width * height * (colour ? 3 : 1)];
                for (var y = 0; y < height; y++)
                {
                    Marshal.Copy(data.Scan0 + y * data.Stride, row, 0, row.Length);
                    for (var x = 0; x < width; x++)
                    {
                        var i = y * width + x;
                        if (colour) row.AsSpan(x * 4, 3).CopyTo(pixels.AsSpan(i * 3));
                        else pixels[i] = (byte)((row[x * 4 + 2] * 299 + row[x * 4 + 1] * 587 + row[x * 4] * 114) / 1000);
                    }
                }
                return pixels;
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }
    }
}
