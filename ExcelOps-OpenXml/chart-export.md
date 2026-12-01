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

`ExportWorksheetCharts` returns charts in drawing order. The collection is empty when there are no charts to render, including worksheets where every chart anchor has collapsed to zero area.

## Install the SkiaSharp encoder

Install the Open XML engine and its optional raster package. Use the same version for both packages. The raster package provides `SkiaChartRasterEncoder` and includes SkiaSharp and Svg.Skia as dependencies.

```bash
dotnet add package CompuMaster.Excel.OpenXml
dotnet add package CompuMaster.Excel.OpenXml.Raster
```

## Image-returning methods on Windows

For applications using `System.Drawing.Image`, Open XML supports `ExportChartImage` for worksheet charts and `ExportChartSheetImage` for a standalone chart sheet. Set `ExcelDataOperationsOptions.LegacyChartRasterEncoder` to a PNG-capable encoder before opening the workbook. The engine requests PNG internally for both methods.

```csharp
using CompuMaster.Excel.ExcelOps;

var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
{
    LegacyChartRasterEncoder = new SkiaChartRasterEncoder()
};

using var workbook = new OpenXmlExcelDataOperations(
    "Report.xlsx", ExcelDataOperationsBase.OpenMode.OpenExistingFile, options);

var images = workbook.ExportChartImage("Results");
try
{
    for (var index = 0; index < images.Length; index++)
    {
        images[index].Save($"chart-{index + 1}.png", System.Drawing.Imaging.ImageFormat.Png);
    }

    using var chartSheet = workbook.ExportChartSheetImage("Trend");
    chartSheet.Save("trend.png", System.Drawing.Imaging.ImageFormat.Png);
}
finally
{
    foreach (var image in images)
    {
        image.Dispose();
    }
}
```

The worksheet images follow drawing order. A worksheet with no renderable charts returns an empty array even when no encoder is configured. Each image stays usable after the workbook is closed. Dispose every image when finished. On Linux and macOS, use `ExportWorksheetCharts` and `ExportChartSheet` for SVG or encoded raster bytes.

## Backend and format

| Engine | Backend | Formats | Requirements |
| --- | --- | --- | --- |
| Open XML | `EngineDefault` or `OpenXmlSvg` | SVG by default. Accepts `svg` and `.svg` case-insensitively. | Existing Open XML runtime. |
| Open XML with the optional Skia encoder | `EngineDefault` or `OpenXmlSvg` | PNG, JPEG and WebP. | `CompuMaster.Excel.OpenXml.Raster` with SVG and native Skia dependencies. |
| Microsoft Excel | `EngineDefault` or `NativeExcel` | PNG by default, JPEG (`jpg` or `jpeg`) and GIF. | Windows with Excel and the selected graphics filter installed. |
| Other ExcelOps engines | Encoded API base implementation | Unsupported unless an engine implements it. | The existing image APIs remain engine-specific. |

An incompatible backend, chart type or format raises `NotSupportedException`. Format selection is independent of the HTML output mode. The SVG path uses the existing Open XML dependencies.

### Export raster bytes with SkiaSharp

Pass `SkiaChartRasterEncoder` in `ChartExportOptions` on each export. This works for worksheet charts and chart sheets on Windows, Linux and macOS with the appropriate native Skia assets.

```csharp
using System.IO;
using CompuMaster.Excel.ExcelOps;

using var workbook = new OpenXmlExcelDataOperations(
    "Report.xlsx", ExcelDataOperationsBase.OpenMode.OpenExistingFile,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));

var rendering = new ChartExportOptions
{
    Backend = ChartRenderBackend.OpenXmlSvg,
    Format = "png", // "png" for PNG, "webp" for WebP, "jpg" or "jpeg" for JPEG.
    RasterEncoder = new SkiaChartRasterEncoder()
};

var charts = workbook.ExportWorksheetCharts("Results", rendering);
for (var index = 0; index < charts.Count; index++)
{
    var chart = charts[index];
    File.WriteAllBytes($"chart-{index + 1}.{chart.FileExtension}", chart.ToArray());
}

var chartSheet = workbook.ExportChartSheet("Trend", rendering);
File.WriteAllBytes($"trend.{chartSheet.FileExtension}", chartSheet.ToArray());
```

`FileExtension` follows the encoded format. Both `"jpg"` and `"jpeg"` produce the `jpg` extension.

Use `ToSkiaBitmap()` from the raster package to get a caller-owned `SKBitmap` from any raster chart. Each call decodes the image to a new bitmap. Dispose it when finished. The bitmap remains usable after the workbook is closed.

```csharp
using var bitmap = workbook.ExportChartSheet("Trend", rendering).ToSkiaBitmap();
```

You can also call `chart.ToSkiaBitmap()` for an item returned by `ExportWorksheetCharts`. Set `Format = "png"` when you want a lossless bitmap. SVG output must first be exported in a raster format.

To build the optional encoder package from a checkout, run `dotnet pack ExcelOps-OpenXml-Raster/ExcelOps-OpenXml-Raster.csproj -o artifacts/chart-raster-pack`. Add the resulting directory as a local NuGet source or reference the project directly.

Microsoft Excel provides the native reference through `Chart.Export`. Its encoded API returns the installed filter's output bytes directly. Select this backend on a Microsoft Excel workbook instance. Native chart sheets support embedded or linked HTML images in a chart-sheet-only export. Worksheet HTML export is unavailable in that engine. [Microsoft documentation](https://learn.microsoft.com/en-us/office/vba/api/excel.chart.export)

The optional encoder uses Svg.Skia and SkiaSharp. It needs the native asset for the deployment platform and may require system font configuration. Avalonia also uses platform-specific graphics dependencies. The static renderer and encoder use no UI services. [SkiaSharp packages](https://github.com/mono/SkiaSharp/blob/main/documentation/dev/packages.md) · [Avalonia supported platforms](https://docs.avaloniaui.net/docs/supported-platforms)

## Display chart images in GUI frameworks

Use the PNG `chartSheet` from the [SkiaSharp raster export example](#export-raster-bytes-with-skiasharp). A worksheet chart exported with the same options works too. Each GUI framework loads the stream into its own image type. In the examples below, `chartImage` is an existing image control.

### Avalonia

```csharp
using var stream = chartSheet.OpenRead();
var bitmap = new Avalonia.Media.Imaging.Bitmap(stream);
chartImage.Source = bitmap;
```

Dispose the bitmap after clearing or replacing it in the control. [Avalonia image guide](https://docs.avaloniaui.net/docs/how-to/image-how-to)

### WPF

```csharp
using var stream = chartSheet.OpenRead();
var bitmap = new System.Windows.Media.Imaging.BitmapImage();
bitmap.BeginInit();
bitmap.CacheOption = System.Windows.Media.Imaging.BitmapCacheOption.OnLoad;
bitmap.StreamSource = stream;
bitmap.EndInit();
chartImage.Source = bitmap;
```

`OnLoad` loads the pixels during initialization, so the stream can be closed after `EndInit()`. [WPF BitmapImage.StreamSource](https://learn.microsoft.com/en-us/dotnet/api/system.windows.media.imaging.bitmapimage.streamsource)

### .NET MAUI

```csharp
chartImage.Source = Microsoft.Maui.Controls.ImageSource.FromStream(chartSheet.OpenRead);
```

Pass `OpenRead` as a method so MAUI receives a fresh stream each time it loads the image. [MAUI ImageSource.FromStream](https://learn.microsoft.com/en-us/dotnet/api/microsoft.maui.controls.imagesource.fromstream)

### Windows Forms

With the [Windows image-returning methods](#image-returning-methods-on-windows) configured, assign `workbook.ExportChartSheetImage("Trend")` to `PictureBox.Image`. Dispose the returned image after clearing or replacing it in the control.

Use [`ToSkiaBitmap()`](#export-raster-bytes-with-skiasharp) when drawing the chart on a SkiaSharp canvas.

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

Set `ChartRendering` with `Embed` or `Files`. The workbook sheet-type and visibility filters apply independently. Pass `ExportChartSheets = true` to include chart sheets. Open XML positions embedded worksheet charts above the cell table using their saved drawing anchors, sizes and drawing order. A bounded worksheet export keeps intersecting charts and clips them at the exported range. Chart-bearing tables use saved row heights and column widths. Browser text and table layout can expand rows beyond the saved height. Two-cell anchors use the same column width conversion as structural chart edits and approximate workbooks with other Normal fonts. A worksheet chart whose two-cell anchor has zero width or height is omitted from image and HTML exports. For example, hiding every row spanned by a chart can collapse its height to zero.

## Coverage

| Chart family | Implemented variants | Automated checks |
| --- | --- | --- |
| Column and horizontal bar | Clustered, stacked, 100% stacked, gap width and overlap. | Synthetic SVG marks and stack alignment. |
| Line and area | Standard, stacked and 100% stacked on category axes. Straight and smoothed line segments, basic markers and gap modes. | Synthetic standard line and area. |
| Combination | Columns with lines on a shared or separate value scale. A scatter or bubble group can share a vertical category chart's plot with separate numeric axes. | Synthetic secondary-axis labels, mark counts and SVG geometry. |
| Pie and doughnut | 2-D slices and rings, first-slice angle, explosion and basic data labels. | Synthetic slices and chart-sheet export. |
| Scatter and bubble | Separate numeric X and Y axes, scatter markers and straight or smoothed lines, bubble size by area or width. One group, with multiple series. | Synthetic irregular X spacing, line styles and bubble size ratios. |
| Radar | Line, marked and filled radar with category spokes and major grid rings. | Synthetic paths and markers. |
| Stock | High-low-close and open-high-low-close. A separate bar group can carry volume. | Synthetic wicks, closing marks and candle bodies. |
| Split pie | Pie of Pie and Bar of Pie. Supports saved position, value, percentage and custom splits. | Synthetic secondary slices and bar segments. |
| Classic 3-D and surface | Projected bar and column shapes, line and area ribbons, extruded pie slices, surface mesh, wireframe and top-down color contours. | Synthetic 3-D faces, contour bands and worksheet dimensions. |
| Modern ChartEx | Histogram, Pareto, waterfall, box and whisker, treemap, sunburst and funnel. | Synthetic distributions, hierarchy proportions, worksheet references, cached data and HTML export. |
| Filled map | Numeric or categorical color data with embedded offline country boundaries or caller-supplied local polygons. | Synthetic country aliases, custom map regions and color scale. |

Microsoft describes the chart families and variant names in its chart catalog. [Available chart types in Office](https://support.microsoft.com/en-us/excel/available-chart-types-in-office)

ChartEx reads saved levels or direct local worksheet references. Excel-generated names such as `_xlchart.v1.14` can point to a rectangular hierarchy. For example, a treemap can use two text columns for parent and leaf names and a third column for sizing. The renderer approximates automatic histogram bin widths, treemap subdivision and default ChartEx styling. Use an explicit histogram bin width or count when the binning must be reproducible.

Three-dimensional charts use the saved rotation, depth, perspective and right-angle settings in a software projection. Perspective columns narrow when the scene turns and the fitted projection stays centred. For example, a cone-to-maximum column retains a wider tip when its value falls short of the axis limit. Three-dimensional line ribbons follow the saved category spacing. Stacked area series share a depth plane. Surface and contour charts split the mesh at value-axis tick boundaries and honor saved band colors. Their legends show value intervals. Lighting, overlapping faces and the fitted scene remain approximate. Use the Excel native exporter when the exact 3-D appearance is required.

Built-in filled maps resolve country names in several languages and ISO country codes from Natural Earth at 1:110m. For example, `Deutschland`, `FRA` and `ITA` can be rendered without a network connection or a separate data provider. The default supports the 177 features available at this resolution and uses the dataset's de facto borders. Set `ChartExportOptions.MapRegionSource` to supply more detailed boundaries, such as states or postcodes, with one common coordinate system for all regions. Unresolved or ambiguous names raise an exception. Excel's provider cache, exact borders and viewport can differ. [Natural Earth countries v5.1.2](https://github.com/nvkelso/natural-earth-vector/blob/v5.1.2/geojson/ne_110m_admin_0_countries.geojson) · [Natural Earth terms](https://www.naturalearthdata.com/about/terms-of-use/) · [Microsoft ChartEx geography](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5e722ee2-d933-454f-8198-8490cbf17e77)

The source GeoJSON SHA-256 is `6866c877d39cba9c357620878839b336d569f8c662d3cfab4cb1dbe2d39c977f`. Rebuild the resource with `python tools/build-chart-map-data.py INPUT.geojson ExcelOps-OpenXml/ChartCountries.tsv.gz`.

Classic date axes use serial dates to place points at calendar intervals, including gaps between dates. They accept day, month and year tick units and workbook-specific date systems. For 2-D charts, points without a valid date are omitted and the remaining points retain their category indices. At least one valid date is required. Spatial charts require complete dates. The renderer approximates Excel's automatic date bounds. Logarithmic value axes use the saved base and skip nonpositive values. Percentage stacking requires a linear axis.

Classic axes honor saved line widths, dash patterns and cap styles. Explicit major and minor tick marks can point inward, outward or across the axis. Category and value grids use the saved spacing and stroke, including for a hidden axis with an explicit grid. Legacy gridlines with no assigned stroke or chart-style preset use a darker gray. A linear axis without a saved minor unit divides each major interval into five parts. Date grids use their saved day, month or year intervals. Radar rings and projected 3-D grids also use the saved stroke. System-dotted gridlines thinner than one pixel use a one-pixel stroke to stay visible at the normal display scale.

Axis labels, axis titles, legends and data labels honor the saved font family, size, color, bold and italic settings. An axis title uses the first rich-text run and its inherited settings for the full title. Theme heading and body font references resolve from the workbook. Axis titles reserve space beside tick labels unless they are set to overlay the plot. For axis margins and legend wrapping, the renderer estimates text advances using the resolved font settings, with metrics for common font families and a portable fallback. Browser font substitution and exact Excel text shaping can still produce different wraps. A manually positioned horizontal bar plot can shift within the frame to fit its value labels while retaining its saved width.

An unformatted classic chart frame uses a white background. Classic style IDs 1–48 provide theme-based palettes, light or dark backgrounds, and graduated column and bar fills for applicable styles. For example, style 34 uses a light-gray plot area and style 42 uses a black frame, dark-gray plot and light text. Dark-style bubbles use a highlight gradient and a soft shadow. Saved chart, series and point paint takes precedence over the corresponding style defaults. Bubble diameters use the smaller chart dimension and approximate Excel's response to the saved scale percentage. [Excel bubble scale](https://learn.microsoft.com/en-us/office/vba/api/excel.chartgroup.bubblescale)

Built-in and custom value-axis display units apply to tick labels. For example, an axis with display units set to millions and number format `0.0` shows `2.5` at the tick for `2500000`. Data positions and axis bounds use the original values. The optional Excel display-unit caption is not drawn. When a value data label has no separate number format, the renderer uses the format saved with the series data. [Open XML axis display units](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.displayunits?view=openxml-3.0.1)

A doughnut chart can share its saved plot rectangle with a scatter group that uses hidden value axes. For example, the scatter series can draw a needle over a doughnut gauge using fixed X and Y bounds. A vertical column, line or area plot can share its rectangle with one scatter group that has separate numeric X and Y axes. A hidden automatic X axis can align one-based scatter points with category centres. The renderer accepts the corresponding stored bubble combination. Excel can convert the other series when creating that combination. Other circular combinations and combinations that need a numeric axis shared with a category group remain unsupported.

Open XML uses saved chart data by default. For example, a series with a saved `numCache` renders the values in that cache after a source cell is edited. A missing classic cache can read a direct single-row or single-column A1 reference within the workbook. If an uncached multi-level category reference is saved as `#REF!`, the renderer keeps the values and leaves the category labels blank, as Excel does.

To render from the open workbook after an edit, recalculate its formulas and select `UseCurrentWorksheetValues`. The same option applies to SVG, raster encoding and HTML. It leaves the saved chart data intact.

```csharp
workbook.RecalculateAll();
var rendering = new ChartExportOptions { UseCurrentWorksheetValues = true };
var charts = workbook.ExportWorksheetCharts("Results", rendering);
```

Classic linked data supports local A1 references. ChartEx dimensions additionally support local ranges resolved through static names. Literal points remain available in either mode. Missing calculated cell values raise `MissingCalculatedCellValueException`. External links, dynamic references and classic multi-level categories cannot be refreshed by this option. For those sources, update and save the chart caches in Excel and use the default export.

The SVG layout uses a saved chart title or the single series name when the workbook explicitly enables an automatic chart title. It honors the title's overlay setting and saved basic title typography. The common Excel style 2 uses a bold title with the workbook's dark theme text color. [Microsoft chart title behavior](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a87b8094-484e-49fd-bdf7-ae3ed95e9572)

Manual plot layout accepts absolute edges, offsets relative to automatic placement, and explicit width and height fractions. An outer target includes the axis labels. An inner target specifies the data rectangle. Saved positions also apply to chart titles, Cartesian axis titles and legends. An explicitly styled legend uses its saved fill, border and size. In one Excel reference, the chart title glyphs began within one pixel and the line legend key began within one pixel of the native PNG. Text width can differ with the available fonts. In the Windows Excel plot reference, the tested inner, outer, and invalid-layout fallback rectangles matched within one pixel on every edge. [Microsoft layout modes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/bb8565e7-dfea-453f-868b-ae680ab8a823)

The SVG layout supports common titles, legends, axis bounds, crossings and value number formats, category rotations, multi-level category labels and basic solid DrawingML or workbook theme colors. Automatic value-axis intervals account for the plot dimensions and axis direction. The ticks matched the Excel reference for one dataset across line, column, scatter and horizontal bar charts in three sizes. The automatic bounds also account for closely grouped positive and negative values. The minimum, maximum and major interval matched 140 synthetic Excel value-axis cases across column, line, horizontal bar, area and scatter charts and nine numeric X-axis cases. Scatter axes also account for the fitted trendline and its saved forecast. The tested scatter chart used an automatic Y maximum of 16. A six-unit forecast increased both maxima to 20 in Excel and Open XML. [Microsoft's historical automatic-axis rules](https://ftp.zx.net.nz/pub/archive/ftp.microsoft.com/MISC/KB/en-us/101/939.HTM)

Saved data-label positions apply to Cartesian, scatter, bubble, pie and doughnut charts. Pie and doughnut charts reserve space for outside labels and render explicitly formatted, enabled leader lines. In a reference pie, the four pie edges and the first visible pixel of a moved label were within one pixel of Excel. The outside-label reference in Excel included overlapping labels when several slices were narrow. Placement uses the saved position and may have the same overlap. [Microsoft data-label positions](https://learn.microsoft.com/en-us/office/vba/api/excel.xldatalabelposition)

Picture markers use PNG, JPEG, GIF or WebP image parts embedded in the chart. Repeated markers share a single image inside the SVG. A linked, missing or unsupported picture uses a circular marker. The embedded PNG was checked in static SVG and raster output. In the Excel picture-marker reference, all six marker images were present. Their centroids differed by at most six pixels per axis after the trendline scale correction.

Known differences include detailed effects from Excel chart-style presets, mixed formatting within a label, shape-specific gradient contours, decorative pattern phase, exact 3-D lighting, and chart drawing layers. Pie and doughnut best-fit labels move outside when their estimated text box cannot fit inside the slice or ring. Automatic outside labels are arranged separately on each side and can wrap into a side gutter. Saved individual positions remain in effect. ChartEx category labels that exceed their available width use an ellipsis and retain the full label in the SVG accessibility markup. Funnel values are shown when they fit in their bars. Placement and collision handling can still differ from Excel. Excel may choose a different automatic value-axis interval in other datasets. Save explicit minimum, maximum and major unit values when the scale must remain fixed.

Worksheet chart images use the saved position, scale, rotation and flips of their chart frames, including frames in nested groups. SVG and raster output use each transformed frame's bounding box. HTML places the image at that box and clips it to the exported range. For example, rotating a 120 by 80 pixel frame by 90 degrees produces an 80 by 120 pixel chart image. An empty line chart retains its chart frame, saved title and axes. Other chart types still require series data.

Classic two-dimensional charts render DrawingML linear, rectangular-path and circular gradients with per-stop colors and opacity. Shape paths use a fitted circular gradient. Discrete DrawingML patterns use vector tiles. The five tested patterns matched local Excel foreground coverage over an eight-pixel-square tile. In three rectangular gradient cases, the mean maximum RGB-channel difference across normalized bar samples was between 6 and 8 on a 255-point scale. The visible bar bounds still differed by up to seven pixels. [Microsoft gradient path types](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.pathgradientfill?view=openxml-3.0.1)

Cartesian and scatter series can render linear, logarithmic, exponential, power, polynomial and moving-average trendlines. For fitted trends, the chart can also display the equation and R-squared using the saved number format and label position. The coefficients and R-squared matched all seven Windows Excel reference charts after normalizing decimal separators and exponent notation. Automatic label placement and exponential typography can still differ. The renderer also supports fixed, percentage, standard-deviation, standard-error and custom error bars. For example, a series with a fixed error of 1 draws a capped range from each value minus 1 to each value plus 1. Statistical and projected positions can differ from Excel. [Microsoft trendline options](https://support.microsoft.com/en-us/office/trendline-options-in-office)

The automated chart and HTML contract tests use synthetic workbooks. The initial SVG implementation passed the repository CI on Windows, Linux and macOS. The extended diagram families, Skia PNG, JPEG and WebP encoding, and HTML tests passed locally with .NET 8 on Windows x64, Ubuntu x64 and macOS arm64. The extended chart and raster tests also passed on Windows under .NET Framework 4.8.

Windows Excel 16.0 build 20625 reference cases covered embedded scatter and bubble charts and a scatter chart sheet. Sixteen further PNG comparisons covered radar, stock, Pie of Pie, Bar of Pie, 3-D column, line, area and pie, surface, histogram, Pareto, waterfall, box and whisker, treemap, sunburst and funnel.

The native dashboard reference tests generate clustered, stacked and 100% stacked columns and a column and line combination on separate value axes. They verify saved plot geometry against Excel within two CSS pixels, and check category order, legend order, normalized bar heights and axis labels. In separate 480 by 320 pixel perspective column samples, the difference in the horizontal extent of the coloured faces fell from about 61 to 11 pixels at a 25-degree rotation and from 138 to 19 pixels at a 60-degree rotation. Vertical position and projection can still differ.

For the scatter chart sheet, the native PNG and SVG matched in outer size. For the 3-D pie reference, the saved 480-pixel anchor produced a 492-pixel native PNG. The SVG uses the saved anchor width. At 480 by 320 pixels, the revised projection improved two-pixel saturated-mark overlap from 0.15 to 0.73 for the 3-D line reference and from 0.32 to 0.69 for the surface reference. The metric compares mark locations and varies with the reference data and plot size. Placement and shading still differ from Excel. A filled-map reference with six countries was also rendered using local boundary rings. Two additional Excel-authored charts verified that a linear trendline, fixed error indicators and a two-color column gradient could be loaded and rendered to SVG. The SVG matched the saved gradient colors and had six capped error indicators. Excel supplied the series name as an automatic title in the trendline workbook. Including that title and its layout space reduced the top trendline endpoint's vertical difference from approximately 41 to 6 pixels at a 320-pixel chart height. The automatic plot rectangles still differ by several pixels.

For reference comparisons, check the chart extent, plot rectangle and normalized mark coordinates separately. Where a native PNG is available, compare stable colored marks after rendering the SVG at the same size. A small edge tolerance accounts for antialiasing. Large shifts and scale differences are layout discrepancies. [Open XML compatibility](COMPATIBILITY.md#chart-rendering)
