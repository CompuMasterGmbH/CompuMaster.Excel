# Headless PDF export

`CompuMaster.Excel.OpenXml` exports print-ready PDFs from worksheets, chart sheets, ordered sheet selections and workbooks. Use the common ExcelOps file or stream methods. A workbook export follows the visible sheet order. An explicit selection follows the supplied order and can include hidden sheets.

```csharp
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using CompuMaster.Excel.ExcelOps;

using var workbook = new OpenXmlExcelDataOperations(
    "report.xlsx",
    ExcelDataOperationsBase.OpenMode.OpenExistingFile,
    new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));

ExcelDataOperationsBase excel = workbook;
{
    excel.ExportSheetToPdf("Summary", "summary.pdf");
    excel.ExportWorkbookToPdf("report.pdf");

    var diagnostics = new List<string>();
    using var destination = File.Create("selected.pdf");
    excel.ExportSheetsToPdfStream(new[] { "Summary", "Chart 1" }, destination,
        new ExcelPdfExportOptions
        {
            FromPageIndex = 0,
            ToPageIndex = 2,
            Culture = CultureInfo.GetCultureInfo("en-US"),
            ReportDiagnostic = diagnostics.Add
        });
}
```

Use `ExportSheetToPdfStream` or `ExportWorkbookToPdfStream` for the other stream entry points, and `ExportSheetsToPdf` to write the ordered selection directly to a file. Page indexes are zero-based, inclusive, and apply to the combined output after layout. The exporter leaves the stream open and writes the PDF at its current position. It stages the PDF in memory before writing, so rendering failures leave the destination stream untouched. The file APIs stage output in the destination directory before replacing an existing PDF. The resulting PDF can be sent to a print service or opened in a PDF viewer for printing.

## Layout and rendering

PDF and printer-ready PDF use the same worksheet page plan. It uses saved print areas, repeated title rows and columns, margins, paper sizes, orientation, page order, manual page breaks, zoom, fit-to-page, hidden rows and columns, and odd, even and first-page headers and footers. Letter, Legal, A3, A4 and A5 are supported. Worksheet print options can enable gridlines, row and column headings, and centering. If deleting a repeated row or column band leaves a `#REF!` component in the saved print titles, the exporter suppresses all print titles like Excel. Header and footer field codes support page numbers, sheet and file names, date and time, and basic font styling. Date and time fields use the export start time.

Cells use the workbook's saved row height, column width, cell and differential styles, styles inherited from rows or columns, and the engine's number-format parser. The exporter supports solid fills, common border styles, merged ranges, alignment, wrapping, shrinking, and text rotation. Wrapped layout uses the selected host font. Merged cells that cross print boundaries and border conflicts can render differently from Excel. Complex-script shaping, per-glyph font fallback, rich text runs, styled table presets, fill patterns, gradients, and some alignment modes are incomplete.

The PDF renderer uses the workbook's indexed color palette for cell text, fills and borders. It paints shared borders after the fills, keeps the full outer stroke inside the printed grid and prefers wider strokes on a shared edge. For example, two adjacent empty columns up to one unscaled point wide with matching thin vertical borders produce one separator on the right. Populated columns keep their individual borders. Use wider columns to keep separate rules visible at small print scales.

At a fixed zoom with a directly assigned, installed Normal font, horizontal pagination converts the saved widths to XLSX screen pixels and estimates the printed widths on a 600 DPI reference grid. It rounds the font height and maximum digit advance to that grid and rounds each column at the requested zoom. For example, the synthetic Arial 10 case fits a 451.7-point A4 print area at 100%, while its unrounded Normal-font estimate exceeds that width. Theme-based Normal fonts use the XLSX pixel-width estimate for pagination. At fixed zoom, cells and drawing anchors keep the unrounded geometry where it fits the planned bands and use the pagination geometry at the width boundary. When Helvetica is unavailable, the exporter tries Arial and then Liberation Sans for both text and width measurements. Without a matching font or a supported substitute, pagination uses a seven-pixel digit width. Excel's actual column widths can vary with its environment. Automatic horizontal splits report the printable width and estimated widths through `ReportDiagnostic`. [XLSX column width conversion](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.column)

Fit-to-page with a directly assigned font rounds the maximum digit advance to the 600 DPI grid before choosing the zoom. For Arial or Helvetica 10 pt as the Normal font, it also applies the measured Excel row height ratio of 121 printer dots per 15 saved points to rows and drawing anchors. A 36 pt row at 74% then prints about 25.8 pt high. Other font sizes and theme fonts retain the saved row height before scaling.

Standard conditional formats support cell comparisons, simple worksheet-relative expressions, text, blank and error conditions, two- and three-color scales, data bars and approximate icon sets. Earlier priorities win for conflicting properties and `stopIfTrue` suppresses later matches. Data bars support solid and gradient fills, saved length limits and a zero position. Some extended x14 data-bar settings use their standard representation. Icon artwork and some bar details are approximations. Full Excel expression rules, extended bars and custom icons can produce diagnostics.

Embedded raster pictures support common Skia-decodable formats and worksheet drawing anchors, crop, resizing and stacking. Rendering clips drawings at print boundaries. Only workbook-embedded image parts are resolved. Vector-only picture formats, linked images, arbitrary DrawingML shapes and grouped pictures can produce diagnostics. Charts use the existing [Open XML chart renderer](chart-export.md) and share its feature coverage and limitations. A chart sheet fits its chart into the selected paper and margins. Chart sheet headers and footers currently produce a diagnostic.

### Worksheet header and footer fields

Each section starts with the family and size of the workbook's Normal style. For example, with a 10 pt Normal style, `&L&"Arial,Fett"&16Summary&R&P` prints a bold 16 pt label on the left and a regular 10 pt page number on the right before scaling. English and German font styles such as `Bold Italic` and `Fett Kursiv` are supported.

Worksheet headers and footers expand `&P` and signed page offsets such as `&P+2`, `&N`, `&A`, `&F`, `&Z`, `&D`, `&T`, and the literal ampersand `&&`. The full print document page count governs `&N`. First, even and odd templates use the page position in the full print document. A worksheet's explicit first page number applies to that worksheet's `&P` sequence. A page range preserves the numbering of the full print document. `&Z` includes the operating system's trailing directory separator for file-backed workbooks. Use the same display culture and fonts as Excel when comparing date, time and text placement. [Excel header and footer codes](https://learn.microsoft.com/en-us/office/vba/excel/concepts/workbooks-and-worksheets/formatting-and-vba-codes-for-headers-and-footers)

For `&G`, the exporter resolves an embedded raster image through the worksheet's VML header and footer drawing, using the saved dimensions and section alignment. For example, `&C&G` in the header displays the center image on each applicable page. Image sizing follows the saved header/footer scaling setting. Missing, linked or unrecognized pictures and VML cropping produce diagnostics. Use Excel for drawings that depend on VML image effects such as cropping. [Excel header pictures](https://learn.microsoft.com/en-us/office/vba/api/excel.pagesetup.centerheaderpicture)

The Windows Excel reference test checks the expanded field text on first, even and odd pages, including a worksheet with a custom first page number and asymmetric page and header/footer margins. It verifies Arial and Courier New, regular, bold, italic and bold italic text, font sizes and RGB text color. It compares selected header, footer and body text positions within 3 pt horizontally and 4 pt vertically. An independent headless test checks the field values when exporting an individual page from the middle of the print document.

## Formula values and diagnostics

The default reads the open workbook's stored cell results. It uses saved chart series caches when available and reads referenced worksheet values if the chart requires them. It does not recalculate on export by default. A missing printed or referenced value raises `MissingCalculatedCellValueException`. Set `FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing` to allow the enabled Open XML calculator to fill missing values. This mode reads charts from current worksheet values and may update the open workbook's caches. For a full refresh, enable the calculation engine, call `RecalculateWorkbook` explicitly, and use `CalculateIfMissing` for the export.

Set `ReportDiagnostic` to collect messages for missing values or unsupported features. The engine can leave a missing value blank, use an approximation or skip a drawing while reporting it. Treat diagnostics as part of the export result when fidelity matters. Font substitutions are reported through the same receiver if installed fonts differ from the requested family. Page setup or corrupt package data that prevents a usable layout still fails the export.

## Runtime and fonts

The renderer uses SkiaSharp under the MIT license and the existing SVG output through Svg.Skia under the MIT license. Skia writes PDF page content in points and embeds the font subsets it uses. PDFsharp Core was considered for page generation. It would require separate SVG rendering and its current releases require AGPL or commercial licensing. [SkiaSharp license](https://github.com/mono/SkiaSharp/blob/main/LICENSE.txt), [Svg.Skia license](https://github.com/wieslawsoltes/Svg.Skia#license), [PDFsharp licensing](https://docs.pdfsharp.net/General/License/License.html).

Linux hosts need the matching Skia native library, `fontconfig`, and installed fonts. The project includes the Skia native NuGet packages needed for its supported desktop/server runtimes. Supply the same legally deployable fonts on Excel and the export host for fidelity comparisons. The host font manager tries its default match, Arial and an installed font family when the requested font is unavailable. Fonts are not distributed with the package. PDF metadata and rendering can differ across platforms even when the workbook contents match. [SkiaSharp platform packages](https://github.com/mono/SkiaSharp/blob/main/documentation/dev/packages.md).

## Excel reference comparison

`OpenXmlPdfExport_MatchesExcelForFittedReport` generates a landscape inventory report from row numbers and compares both PDF exports. It checks row order and position on every page, scaled and unscaled headers and footers, and the position, thickness and color of vertical rules across the first data row. The headless tests also cover fixed zoom, hidden cells, repeated headings, and different border colors and weights on narrow empty columns.

The synthetic workbook `ExcelOpsTest/test_data/OpenXmlPdfMixedPrintLayout.xlsx` is generated by `OpenXmlPdfExport_AlignsWithExcelForTheMixedPrintFixture`. The checked-in workbook uses synthetic author metadata and omits the native printer settings part. It includes a color scale, a data bar, borders, a merged title, percentage and date formats, an embedded cropped picture, an embedded column chart, a line chart crossing a manual page break, and a chart sheet. Headless regression tests export this saved workbook on the CI operating systems.

The reference uses Microsoft Excel 16.0 build 20625 on Windows, `ExportAsFixedFormat` with its standard quality, portrait A4 at 100%, 36 pt side margins, 54 pt top and bottom margins, Arial 11 pt as the Normal font and for worksheet and header text, and Arial for chart titles, axes and legends. It honors the saved print area and repeat rows. The Open XML test uses the same workbook and the decimal separator reported by Excel. The SVG chart renderer formats numeric category labels using its chart export rules.

The native comparison requires an exact match for page count, break-marker page membership and repeated title pages. PDF dimensions may differ by 1 pt to account for fractional printer and PDF surface rounding. The fixture checks the horizontal and vertical positions of title, header and body text within 3 pt and 4 pt respectively. The observed difference was at most 0.61 pt horizontally and 1.13 pt vertically. The two A4 pages measure 595.20 × 841.80 pt from Excel and 595.00 × 842.00 pt from Open XML.

Set `COMPUMASTER_EXCEL_PDF_REFERENCE_PATH` to an empty output directory when running the native test to retain the synthetic workbook and both PDFs. With Poppler, Pillow and NumPy installed, run the raster comparison from the repository root.

```text
python tools/compare-print-pdfs.py excel-reference.pdf openxml-result.pdf raster
```

The script renders both files at 96 DPI, requires the same number of pages, allows a two-pixel raster dimension difference from rounding, and reports pixels with a maximum per-channel change greater than 32 out of 255. It reports both whole-page and nonwhite-region percentages to expose shifts that a mostly white page can hide. The run produced two 794 × 1123 px pages. Page 1 changed on 2.39% of the page and 44.28% of its nonwhite region. Page 2 changed on 0.91% of the page and 47.12% of its nonwhite region. Use these measurements to inspect visual differences. Remaining visible differences include vertical drawing placement, legend and axis layout, and data-bar rendering. Both renderers clip the second chart across the expected page boundary.

### Print setup and picture geometry checks

The reference suite exports worksheets at 75% in portrait and 125% in landscape with asymmetric margins. It checks centered content, hidden rows and columns, and the header's saved scaling behavior. The measured picture width differs from Excel by at most 0.06 pt in these cases. The left edge differs by at most 0.96 pt. Other cases compare both page orders, repeated titles and fit-to-page set to one page wide with unrestricted height. Headless checks cover all five supported paper sizes and zoom with printed headings and gridlines.

In the cropped-picture reference at 100%, both rasters place the left edge at x=437 px. Excel measures 108 × 70 px with the top edge at y=141 px. Open XML measures 107 × 72 px at y=144 px. The column geometry uses the unrounded digit advance in PDF points for both cells and drawing anchors. The renderer preserves saved row heights in points. Excel's reference PDFs render the picture heights at 96% of the saved, zoomed heights in these cases.
