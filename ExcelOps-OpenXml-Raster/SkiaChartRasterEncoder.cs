using System;
using System.IO;
using SkiaSharp;
using Svg.Skia;

namespace CompuMaster.Excel.ExcelOps
{
    /// <summary>Encodes chart SVGs as PNG, JPEG or WebP using Skia.</summary>
    public sealed class SkiaChartRasterEncoder : IChartRasterEncoder
    {
        private readonly long _maxPixelCount;

        /// <summary>Creates a raster encoder with a configurable pixel limit.</summary>
        /// <param name="maxPixelCount">The maximum number of pixels in a raster image.</param>
        /// <exception cref="ArgumentOutOfRangeException"><paramref name="maxPixelCount"/> is nonpositive.</exception>
        public SkiaChartRasterEncoder(long maxPixelCount = 32L * 1024 * 1024)
        {
            if (maxPixelCount <= 0)
                throw new ArgumentOutOfRangeException(nameof(maxPixelCount));

            _maxPixelCount = maxPixelCount;
        }

        /// <inheritdoc/>
        public bool SupportsFormat(string format)
        {
            return format is "png" or "jpeg" or "jpg" or "webp";
        }

        /// <inheritdoc/>
        /// <exception cref="ArgumentException">The source image is not an SVG.</exception>
        /// <exception cref="ArgumentOutOfRangeException">The dimensions are invalid or exceed the encoder's pixel limit.</exception>
        /// <exception cref="NotSupportedException">The raster encoder does not support the requested format.</exception>
        public RenderedChart Encode(RenderedChart svg, string format, double width, double height)
        {
            if (svg == null)
                throw new ArgumentNullException(nameof(svg));
            if (!String.Equals(svg.MediaType, "image/svg+xml", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("The source image must be an SVG.", nameof(svg));

            (SKEncodedImageFormat Type, string Mime, string Extension) output = format switch
            {
                "png" => (SKEncodedImageFormat.Png, "image/png", "png"),
                "jpeg" or "jpg" => (SKEncodedImageFormat.Jpeg, "image/jpeg", "jpg"),
                "webp" => (SKEncodedImageFormat.Webp, "image/webp", "webp"),
                _ => throw new NotSupportedException($"The Skia encoder does not support the '{format}' image format.")
            };

            int pixelsX = PixelDimension(width, nameof(width));
            int pixelsY = PixelDimension(height, nameof(height));
            if ((long)pixelsX * pixelsY > _maxPixelCount)
                throw new ArgumentOutOfRangeException(nameof(width), "The requested raster image exceeds the encoder's pixel limit.");

            using var stream = svg.OpenRead();
            using var parsed = new SKSvg();
            var picture = parsed.Load(stream);
            if (picture == null)
                throw new InvalidDataException("The Skia encoder could not read the chart SVG.");

            var info = new SKImageInfo(pixelsX, pixelsY, SKColorType.Rgba8888, SKAlphaType.Premul);
            using var surface = SKSurface.Create(info);
            if (surface == null)
                throw new InvalidOperationException("The Skia encoder could not allocate the raster image.");

            surface.Canvas.Clear(output.Type == SKEncodedImageFormat.Jpeg ? SKColors.White : SKColors.Transparent);
            surface.Canvas.Scale((float)(pixelsX / width), (float)(pixelsY / height));
            surface.Canvas.DrawPicture(picture);
            using var bitmap = surface.Snapshot();
            using var image = bitmap.Encode(output.Type, 90);
            if (image == null)
                throw new InvalidOperationException("The Skia encoder could not write the raster image.");

            return new RenderedChart(image.ToArray(), output.Mime, output.Extension, svg.Name);
        }

        private static int PixelDimension(double size, string parameter)
        {
            if (!(size > 0 && size <= Int32.MaxValue))
                throw new ArgumentOutOfRangeException(parameter, "A raster dimension must be positive and representable in pixels.");

            return (int)Math.Ceiling(size);
        }
    }
}
