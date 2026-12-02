# Embedded worksheet media in HTML

The shared ExcelOps HTML API uses the same media options for a worksheet and for each included worksheet in a workbook. The [Open XML compatibility guide](COMPATIBILITY.md) and [chart renderer coverage](chart-export.md#coverage) describe the rendering differences from Excel.

## Engine support

| Engine | Shared HTML export and worksheet defaults | Explicit worksheet `Embed` and `Files` | Selected chart sheets | Separate engine APIs |
| --- | --- | --- | --- | --- |
| Open XML | Cell grid. Both worksheet media modes default to `EngineDefault` and omit drawings. | Embedded pictures and supported chart types on Windows and Linux. | `ExportChartSheets = true` selects them. The default chart-sheet output embeds the chart. | Encoded chart export, with SVG and optional raster encoding. |
| EPPlus 4 FixCalcs | Cell grid. Both worksheet media defaults omit drawings. | Rejects an included, explicitly requested picture or chart with its sheet and drawing name. Worksheets without matching drawings still export. | Selected chart sheets require `ChartSheetOutputMode = Omit` or another engine. | The adapter has no chart-image renderer. |
| EPPlus Polyform | Cell grid. Both worksheet media defaults omit drawings. | Same ExcelOps contract as EPPlus 4 FixCalcs. | Same ExcelOps contract as EPPlus 4 FixCalcs. | The adapter has no chart-image renderer. |
| Microsoft Excel Interop | Shared HTML export raises `NotSupportedException`. | Unavailable. | Unavailable through shared HTML. | Encoded and legacy native chart-image export on Windows with Excel installed. |
| FreeSpire.XLS | Shared HTML export raises `NotSupportedException`. | Unavailable through shared HTML. | Unavailable through shared HTML. | Separate Windows `SaveToHtml` and `SaveWorksheetToHtml` methods and vendor-backed legacy chart-image export. |
| Spire.XLS | Shared HTML export raises `NotSupportedException`. | Unavailable through shared HTML. | Unavailable through shared HTML. | Separate Windows `SaveToHtml` and `SaveWorksheetToHtml` methods and vendor-backed legacy chart-image export. |

The standalone Spire methods use the vendor's output rules, including the adapter's inline-image setting for `SaveWorksheetToHtml`. The output modes and budgets on ExcelOps HTML options apply to the shared API.
In a Windows probe with three synthetic worksheet charts and one PNG picture, FreeSpire.XLS wrote four linked assets from `SaveToHtml`. Its `SaveWorksheetToHtml` embedded three BMP chart images and the PNG picture. The Spire.XLS evaluation build produced the same results. Licensed Spire.XLS behavior was unavailable for verification.

## Media modes

| Mode | `PictureOutputMode` and `ChartOutputMode` on a worksheet |
| --- | --- |
| `EngineDefault` | Uses the engine's existing worksheet output. |
| `Omit` | Explicitly omits that kind of drawing. |
| `Embed` | Writes an image data URL. The HTML is self-contained with respect to the exported workbook media. |
| `Files` | Writes encoded images separately and links to them by relative URL. |

`ExportChartSheets` is a workbook filter, off by default. When enabled, `ChartSheetOutputMode` controls the selected standalone chart sheets independently. `EngineDefault` and `Embed` embed the image, `Files` links to an asset, and `Omit` keeps the sheet section with the configured empty-sheet placeholder. Use `ExportChartSheets = false` to remove those sections. A direct chart-sheet export with `HtmlSheetExportOptions` uses `ChartOutputMode` for the selected chart sheet.

`FullHtmlDocument` writes the whole document. `ContentOnly` writes the sheet section, including the configured title. `TableOnly` writes the engine's worksheet content, including the positioned drawing layer when graphics are selected.

The synchronous and awaitable file overloads put separate assets in a new directory beside the HTML. Move that directory with the HTML. Generated directory and asset names contain no workbook or drawing names. The exporter finishes rendering before writing files and commits the HTML after writing its assets. A rendering, quota, cancellation, or write failure before commit leaves the previous HTML and its assets intact. When a file is replaced successfully, prior asset directories remain available for other pages or readers.

For in-memory output and the overload that appends to a caller's `StringBuilder`, supply `AssetSink` when `Files` produces assets. The delegate receives one complete batch as a dictionary mapping relative URLs to encoded bytes. The caller implements the batch's persistence and rollback. The delegate is invoked after rendering succeeds. Views with no matching graphics produce no asset batch. Use `CancellationToken` on the options to cancel before publishing the batch or replacing a file.

## Examples

```csharp
using CompuMaster.Excel.ExcelOps;

// Engine defaults for both worksheet drawing types.
var defaults = new HtmlWorkbookExportOptions();
string grid = workbook.ExportWorkbookToHtml(defaults).ToString();

// Explicitly omit pictures and worksheet charts.
var omit = new HtmlWorkbookExportOptions
{
    PictureOutputMode = HtmlPictureOutputMode.Omit,
    ChartOutputMode = HtmlChartOutputMode.Omit
};

// Inline pictures, separate worksheet chart assets, and inline standalone charts.
var mixed = new HtmlWorkbookExportOptions
{
    PictureOutputMode = HtmlPictureOutputMode.Embed,
    ChartOutputMode = HtmlChartOutputMode.Files,
    ExportChartSheets = true,
    ChartSheetOutputMode = HtmlChartOutputMode.Embed
};
await workbook.ExportWorkbookToHtmlFileAsync("report.html", mixed);

// Collect separate assets in memory alongside the HTML.
IReadOnlyDictionary<string, byte[]>? assets = null;
mixed.AssetSink = batch => assets = batch;
string html = workbook.ExportWorkbookToHtml(mixed).ToString();
```

Use `ChartRendering` to change the chart backend, format or series source. For example, reference `CompuMaster.Excel.OpenXml.Raster` and set `ChartRendering = new ChartExportOptions { Format = "png", RasterEncoder = new SkiaChartRasterEncoder() }` to render PNG charts.

## Open XML rendering behavior

- Pictures with one-cell, two-cell or absolute anchors use the saved position and size. Direct rectangular pictures retain their crop, rotation, flips, drawing order and alternative text when supplied. Excel descriptions take precedence over titles and drawing names.
- A worksheet range keeps drawings that intersect its visible area and clips overflow at the range edges. An omitted last bound extends the drawing viewport to the worksheet edge. The cell table still ends at its used range. Hidden rows and columns contribute zero size to the drawing geometry. Hidden sheets are excluded from workbook exports by default. Other worksheet shapes, controls, backgrounds and legacy VML figures are outside this export. Grouped pictures, tiled picture fills and linked-only pictures raise contextual `NotSupportedException` when selected. The exporter makes no external picture requests.
- Worksheet pictures use embedded PNG, JPEG, GIF or WebP. The renderer checks the MIME type and image header. SVG is accepted for charts generated by the Open XML renderer. The Skia encoder also supports PNG, JPEG and WebP for charts. Excel vector picture formats such as EMF or WMF need conversion to a supported raster format before export.
- The [chart renderer](chart-export.md) uses saved chart caches by default. When it resolves linked worksheet cells, it applies the HTML formula result options to missing formula values. The default raises `MissingCalculatedCellValueException`. `CalculateIfMissing` attempts calculation when enabled. `MissingFormulaResultText` supplies fallbacks. For a numeric series, use invariant numeric text to supply a point or an empty string to leave a missing point. A chart that needs an unsupported renderer, format or link reports its name and sheet in the error.
- The overlay aligns rows and columns using saved heights and widths. The browser may expand rows to fit text. Column-width conversion uses a seven-pixel digit width. Excel styling such as nonrectangular picture masks, artistic effects, and picture outline styles may differ.

## Resource limits

The same immutable `HtmlExportResourceLimits` instance defines the budgets. Supply it with `ResourceLimits` on the operation options. Every limit is positive.

| Limit | Default |
| --- | ---: |
| `MaxWorksheetCells`, positions per included worksheet | 100,000 |
| `MaxWorkbookCells`, positions per export | 500,000 |
| `MaxOutputCharacters`, ordinary HTML code units | 24,000,000 |
| `MaxGraphics`, processed graphics per export | 1,024 |
| `MaxAssetBytes`, encoded bytes per asset | 16 MiB |
| `MaxTotalAssetBytes`, encoded bytes per export | 128 MiB |
| `MaxImageDimension`, width or height | 16,384 px |
| `MaxImagePixels`, pixel area per graphic | 64 Mi pixels |
| `MaxInlineCharacters`, data URL code units per export | 67,108,864 |
| `MaxTotalOutputCharacters`, ordinary markup and data URLs combined | 100,663,296 |

The grid budget includes empty positions and positions covered by merges within the exported rectangle. Graphic count and bytes include raster pictures used to render charts. Image dimensions cover the decoded raster canvas and the target size before chart rendering. For data URLs, the exporter reserves the prefix length and exactly `4 × ceil(bytes / 3)` UTF-16 code units before Base64 encoding. The dedicated inline allowance leaves the ordinary markup quota intact. Limit failures supply the exceeded limit, configured value and measured requirement in `HtmlExportLimitExceededException`.

A local check of three representative workbooks exported up to 62 sheet sections, 41 graphics, 213 KiB of separate assets and 291,000 inline data URL code units in a single document. The shared grid and markup defaults cover these cases. Larger trusted inputs can supply explicit budgets while retaining separate bounds for ordinary markup and inline content.
