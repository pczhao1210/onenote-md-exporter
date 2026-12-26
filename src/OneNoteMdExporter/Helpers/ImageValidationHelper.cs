using System;
using System.Collections.Generic;
using System.Drawing;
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
                using var thumbnail = new Bitmap(image, new Size(thumbnailWidth, thumbnailHeight));
                var hasVisiblePixel = false;
                var hasNonWhitePixel = false;

                for (var y = 0; y < thumbnail.Height; y++)
                {
                    for (var x = 0; x < thumbnail.Width; x++)
                    {
                        var pixel = thumbnail.GetPixel(x, y);
                        if (pixel.A <= 8)
                            continue;

                        hasVisiblePixel = true;
                        if (pixel.R < 250 || pixel.G < 250 || pixel.B < 250)
                            hasNonWhitePixel = true;
                    }
                }

                if (!hasVisiblePixel)
                {
                    possiblePlaceholder = true;
                    error = "The extracted image is fully transparent.";
                    return false;
                }

                if (!hasNonWhitePixel)
                {
                    possiblePlaceholder = true;
                    error = "The extracted image is blank or entirely white.";
                    return false;
                }

                return true;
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
    }
}
