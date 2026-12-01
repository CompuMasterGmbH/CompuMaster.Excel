# CompuMaster.Excel.OpenXml.Raster

Adds PNG, JPEG and WebP output for charts rendered by `CompuMaster.Excel.OpenXml`. Reference both packages to render a chart from an Open XML workbook. Keep their versions aligned.

```csharp
using CompuMaster.Excel.ExcelOps;

var rendering = new ChartExportOptions
{
    Format = "png",
    RasterEncoder = new SkiaChartRasterEncoder()
};

foreach (var chart in workbook.ExportWorksheetCharts("Results", rendering))
{
    // Use chart.MediaType and chart.OpenRead() to serve or store the image.
}
```

On Windows, set `ExcelDataOperationsOptions.LegacyChartRasterEncoder` to a `SkiaChartRasterEncoder` before opening an Open XML workbook to use `ExportChartImage` and `ExportChartSheetImage`. Dispose the returned images after use.

Use the same options in `HtmlSheetExportOptions.ChartRendering` for embedded or linked HTML images. To read recently edited values, recalculate the workbook and set `UseCurrentWorksheetValues` for supported worksheet references.

The encoder uses SkiaSharp at runtime. Install the native dependencies and fonts required by your deployment. The available fonts can affect the rendered layout.

See the [chart export guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/chart-export.md) for backend, format and HTML options.
