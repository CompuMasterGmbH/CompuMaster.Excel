using System;
using System.IO;
using SkiaSharp;

namespace CompuMaster.Excel.ExcelOps
{
    /// <summary>Converts encoded chart images to SkiaSharp bitmaps.</summary>
    public static class RenderedChartSkiaExtensions
    {
        /// <summary>Decodes a raster chart into a SkiaSharp bitmap.</summary>
        /// <param name="chart">A chart exported in a raster format supported by SkiaSharp.</param>
        /// <returns>A new bitmap owned by the caller.</returns>
        /// <remarks>Each call creates a bitmap. Dispose it when finished. It remains usable after the workbook is closed.</remarks>
        /// <exception cref="ArgumentNullException"><paramref name="chart"/> is null.</exception>
        /// <exception cref="NotSupportedException">The chart is SVG. Export it in a raster format such as PNG first.</exception>
        /// <exception cref="InvalidDataException">SkiaSharp cannot decode the raster image.</exception>
        public static SKBitmap ToSkiaBitmap(this RenderedChart chart)
        {
            if (chart == null)
                throw new ArgumentNullException(nameof(chart));
            if (String.Equals(chart.MediaType, "image/svg+xml", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Export the chart in a raster format, such as PNG, before converting it to an SKBitmap.");

            using var stream = chart.OpenRead();
            return SKBitmap.Decode(stream)
                ?? throw new InvalidDataException("SkiaSharp could not decode the chart image.");
        }
    }
}
