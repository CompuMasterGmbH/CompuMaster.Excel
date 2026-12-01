# CompuMaster.Excel.OpenXml.Raster

Adds PNG, JPEG and WebP output for charts rendered by `CompuMaster.Excel.OpenXml`. Reference both packages to render a chart from an Open XML workbook. Keep their versions aligned.

```bash
dotnet add package CompuMaster.Excel.OpenXml
dotnet add package CompuMaster.Excel.OpenXml.Raster
```

```csharp
using CompuMaster.Excel.ExcelOps;

var rendering = new ChartExportOptions
{
    Format = "png", // "png" for PNG, "webp" for WebP, "jpg" or "jpeg" for JPEG.
    RasterEncoder = new SkiaChartRasterEncoder()
};

foreach (var chart in workbook.ExportWorksheetCharts("Results", rendering))
{
    using var bitmap = chart.ToSkiaBitmap();
    // Draw or process the bitmap using SkiaSharp.
}
```

`ToSkiaBitmap()` creates a new bitmap from an encoded raster chart. Dispose it when finished. For image controls that accept a stream, use `chart.OpenRead()`. [Avalonia, WPF, .NET MAUI and Windows Forms examples](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/chart-export.md#display-chart-images-in-gui-frameworks)

On Windows, set `ExcelDataOperationsOptions.LegacyChartRasterEncoder` to a `SkiaChartRasterEncoder` before opening an Open XML workbook to use `ExportChartImage` and `ExportChartSheetImage`. These methods use PNG internally. Dispose the returned images after use. [Windows example](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/chart-export.md#image-returning-methods-on-windows)

Use the same options in `HtmlSheetExportOptions.ChartRendering` for embedded or linked HTML images. To read recently edited values, recalculate the workbook and set `UseCurrentWorksheetValues` for supported worksheet references.

The encoder uses SkiaSharp at runtime. Install the native dependencies and fonts required by your deployment. The available fonts can affect the rendered layout.

See the [chart export guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/chart-export.md) for backend, format and HTML options.
