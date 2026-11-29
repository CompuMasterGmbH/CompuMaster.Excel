# Chart export

Open XML renders worksheet charts and chart sheets to static SVG on the existing .NET targets. The encoded export API is available on `ExcelDataOperationsBase`. The SVG backend uses only the engine's existing dependencies.

```csharp
using CompuMaster.Excel.ExcelOps;

var rendering = new ChartExportOptions
{
    Backend = ChartRenderBackend.OpenXmlSvg,
    Format = "svg"
};

foreach (var chart in workbook.ExportWorksheetCharts("Results", rendering))
{
    Console.WriteLine($"{chart.Name} ({chart.MediaType})");
    using var image = chart.OpenRead();
    // Copy the stream to the intended destination.
}

var chartSheet = workbook.ExportChartSheet("Trend", rendering);
File.WriteAllBytes("trend." + chartSheet.FileExtension, chartSheet.ToArray());
```

`ExportWorksheetCharts` returns charts in drawing order. An empty result means the worksheet contains no charts. The existing `ExportChartImage` and `ExportChartSheetImage` methods retain their `System.Drawing.Image` signatures and behaviors. Use the encoded API with Open XML.

## Backend and format

| Engine | Backend | Formats | Requirements |
| --- | --- | --- | --- |
| Open XML | `EngineDefault` or `OpenXmlSvg` | SVG by default. Accepts `svg` and `.svg` case-insensitively. | Existing Open XML runtime. |
| Other ExcelOps engines | Encoded API base implementation | Unsupported unless an engine implements it. | The existing image APIs remain engine-specific. |

An incompatible backend, chart type or format raises `NotSupportedException`. The Open XML SVG backend rejects `png` and other raster formats. Format selection is independent of the HTML output mode.

Microsoft Excel provides the native reference through `Chart.Export`. Its output depends on installed Excel graphics filters. [Microsoft documentation](https://learn.microsoft.com/en-us/office/vba/api/excel.chart.export)

SkiaSharp with an SVG adapter is a candidate for an opt-in raster backend. SkiaSharp needs native assets and may require system font configuration. Avalonia also uses platform-specific graphics dependencies. The current static export requires no UI services. Raster backend testing is pending. [SkiaSharp packages](https://github.com/mono/SkiaSharp/blob/main/documentation/dev/packages.md) · [Avalonia supported platforms](https://docs.avaloniaui.net/docs/supported-platforms)

## HTML

```csharp
var options = new HtmlWorkbookExportOptions
{
    ChartOutputMode = HtmlChartOutputMode.Embed,
    ChartRendering = rendering,
    ExportChartSheets = true
};

string selfContainedHtml = workbook.ExportWorkbookToHtml(options).ToString();

options.ChartOutputMode = HtmlChartOutputMode.Files;
await workbook.ExportWorkbookToHtmlFileAsync("results.html", options);
```

| Chart output mode | HTML behavior |
| --- | --- |
| `EngineDefault` | Preserves existing behavior. Open XML worksheet HTML includes cells. |
| `Embed` | Includes chart images as data URLs. Works with in-memory and file exports. |
| `Files` | Writes images into a fresh sibling directory and links to its contents. Requires an HTML file export overload. Keep that directory with the HTML. Replacing the HTML may leave the previous export's asset directory. |
| `Omit` | Omits chart images. A selected chart sheet uses the configured empty-sheet placeholder. |

Set `ChartRendering` with `Embed` or `Files`. The workbook sheet-type and visibility filters apply independently. Pass `ExportChartSheets = true` to include chart sheets. Open XML positions embedded worksheet charts above the cell table using their saved drawing anchors, sizes and drawing order. A bounded worksheet export keeps intersecting charts and clips them at the exported range. Chart-bearing tables use saved row heights and column widths. Browser text and table layout can expand rows beyond the saved height. Two-cell anchors use the same column width conversion as structural chart edits and approximate workbooks with other Normal fonts.

## Coverage

| Chart family | Implemented variants | Automated checks |
| --- | --- | --- |
| Column and horizontal bar | Clustered, stacked, 100% stacked, gap width and overlap. | Synthetic SVG marks and stack alignment. |
| Line and area | Standard, stacked and 100% stacked on category axes. Straight and smoothed line segments, basic markers and gap modes. | Synthetic standard line and area. |
| Combination | Columns with lines on a shared or separate value scale. | Synthetic secondary-axis labels and SVG geometry. |
| Pie and doughnut | 2-D slices and rings, first-slice angle, explosion and basic data labels. | Synthetic slices and chart-sheet export. |
| Scatter and bubble | Separate numeric X and Y axes, scatter markers and straight or smoothed lines, bubble size by area or width. One group, with multiple series. | Synthetic irregular X spacing, line styles and bubble size ratios. |
| Remaining classic 2-D | Radar, stock and the special pie subtypes are pending. | No rendering coverage. |
| Classic 3-D | 3-D column, bar, line, area, pie and surface are pending. | Explicit rejection of a 3-D chart in a synthetic workbook. |
| Modern ChartEx | Histogram, Pareto, waterfall, box and whisker, treemap, sunburst, funnel, filled map and their variants are pending. | No rendering coverage. |

Microsoft describes the chart families and variant names in its chart catalog. [Available chart types in Office](https://support.microsoft.com/en-us/excel/available-chart-types-in-office)

Open XML uses saved chart data when available. For example, a series with a saved `numCache` renders the values in that cache even after a source cell is edited. A missing cache can read a direct single-row or single-column local A1 reference from the workbook. Formula cells require saved or available cell results. Linked workbooks, dynamic source expressions and uncached multi-level categories require Excel to refresh the chart data and save the file first.

The SVG layout supports common titles, legends, axis bounds, crossings and value number formats, category rotations, multi-level category labels and basic solid DrawingML or workbook theme colors. It approximates automatic tick intervals and text measurements. Known gaps include Excel chart-style presets, arbitrary text formatting and manual positions, gradient and pattern fills, marker pictures, Excel's automatic bubble radius and shaded bubble effects, data-label collision handling and leader lines, date and logarithmic axes, trendlines, error bars, and chart drawing layers. For example, Excel may choose a different value-axis interval for the same range. Save explicit minimum, maximum and major unit values when the scale must remain fixed. A headless SVG is a portable representation of supported features. Exact visual equivalence with Excel has not been established.

The automated SVG and HTML contract tests use synthetic workbooks and run without Excel or a browser. They have been run on Windows under .NET 8 and .NET Framework 4.8. A separate Windows Excel reference workbook checked the embedded scatter and bubble charts and a scatter chart sheet. The chart sheet SVG and native PNG agreed on the outer dimensions. The embedded pair measured matching horizontal coordinate ratios after normalizing the plot areas. Default plot dimensions still differed. Linux execution of the chart tests is pending.

For reference comparisons, check the chart extent, plot rectangle and normalized mark coordinates separately. Where a native PNG is available, compare stable colored marks after rendering the SVG at the same size. A small edge tolerance accounts for antialiasing. Large shifts and scale differences are layout discrepancies. [Open XML compatibility](COMPATIBILITY.md#chart-rendering)
