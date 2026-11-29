# Chart export

Open XML renders worksheet charts and chart sheets to static SVG on the existing .NET targets. The encoded export API is available on `ExcelDataOperationsBase`. No Excel installation, native graphics encoder, or UI framework is needed by the SVG backend.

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

Microsoft Excel's [Chart.Export](https://learn.microsoft.com/en-us/office/vba/api/excel.chart.export) is the native reference. Its output depends on installed Excel graphics filters. SkiaSharp and an SVG adapter are candidates for a future opt-in raster backend. SkiaSharp [requires native assets](https://github.com/mono/SkiaSharp/blob/main/documentation/dev/packages.md) and may require system font configuration. Avalonia also draws using platform-specific graphics dependencies and its UI services are unnecessary for the current static export. No raster backend has been evaluated against the rendering tests. [Avalonia supported platforms](https://docs.avaloniaui.net/docs/supported-platforms)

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
| Line and area | Standard, stacked and 100% stacked on category axes. Straight line segments, basic markers and gap modes. | Synthetic standard line and area. |
| Combination | Columns with lines on a shared or separate value scale. | Synthetic secondary-axis labels and SVG geometry. |
| Pie and doughnut | 2-D slices and rings, first-slice angle, explosion and basic data labels. | Synthetic slices and chart-sheet export. |
| Other families | Scatter, bubble, radar, stock, surface, special pie subtypes, 3-D and modern ChartEx are unsupported. | Explicit rejection of a 3-D chart in a synthetic workbook. |

Open XML uses saved chart data when available. For example, a series with a saved `numCache` renders the values in that cache even after a source cell is edited. A missing cache can read a direct single-row or single-column local A1 reference from the workbook. Formula cells require saved or available cell results. Linked workbooks, dynamic source expressions and uncached multi-level categories require Excel to refresh the chart data and save the file first.

The SVG layout supports common titles, legends, axis bounds, value number formats, category rotations, multi-level category labels and basic solid DrawingML or workbook theme colors. It approximates automatic tick intervals and text measurements. Known gaps include Excel chart-style presets, arbitrary text formatting and manual positions, gradient and pattern fills, marker pictures, data-label collision handling and leader lines, date and logarithmic axes, trendlines, error bars, and chart drawing layers. For example, Excel may choose a different value-axis interval for the same range. Save explicit minimum, maximum and major unit values when the scale must remain fixed. A headless SVG is a portable representation of supported features. Exact visual equivalence with Excel has not been established.

The automated SVG and HTML contract tests use synthetic workbooks. No browser or native Excel instance is needed by these tests. See [Open XML compatibility](COMPATIBILITY.md#chart-rendering) for the applicable data and layout constraints.
