# CompuMaster.Excel

A bunch of libraries to access and edit Excel files with common interface for several Excel engines

## Why this project?

### Worksheet preview for Avalonia

Embed a read-only XLSX worksheet view in an Avalonia app with the [worksheet preview control](ExcelOps-Avalonia/README.md). [CompuMaster XLSX](ExcelOps-Avalonia/README.md#run-compumaster-xlsx) uses the control in a standalone editor that can open, edit, and save workbooks. The same bounded Open XML viewport API can be used from .NET Framework 4.8, as the Windows Forms sample demonstrates.

### One common API for several Excel engines

  * **CompuMaster.Excel.ExcelOps**
    * Provides the common API for all following Excel engines
    * Sometimes there is the need to switch the Excel engine under the hood, because the standard MS Excel engine (via COM interop) is too slow for many operations.
    * Depending on your custom project or developer license, you might want/require to use a specific alternative Excel engine
    * Allow parallel use of several Excel engines in your project
        * at least for some work items, you need Excel engine A, while for some other work item you need Excel engine B because of its feature set, bugs, etc.
        * allow step-by-step-migrations instead of one big migration task
  * **CompuMaster.Excel.MicrosoftExcel**
    * Use Microsoft.Office.Interop.Excel v15 (MS Office 2013) or higher, for solutions targetting .NET Framework 4.8 or .NET 6 or higher
  * **CompuMaster.Excel.EpplusFreeFixCalcsEdition** 
    * Based on EPPlus 4.5.3.3 with LGPL license for solutions targeting .NET Framework 4.8, .NET Standard 2.0, .NET 6, or .NET 8 and higher
  * **CompuMaster.Excel.EpplusPolyformEdition**
    * Use latest Epplus with Epplus Software's polyform license for solutions targetting .NET Framework 4.8 or .NET 6 or higher
  * **CompuMaster.Excel.FreeSpireXls**
    * Use FreeSpire.Xls for solutions targetting .NET Framework 4.8 or .NET 6 or higher

  * **CompuMaster.Excel.ClosedXml**
    * Read, edit, and export Excel workbooks through ExcelOps using ClosedXML. See the [engine guide](ExcelOps-ClosedXml/README.md) for supported operations and limitations.
  * **CompuMaster.Excel.OpenXml**
    * Automate Excel workbooks on Windows, Linux and macOS without installing Microsoft Excel. Edit templates, recalculate formulas, update references and export worksheets and charts. See the [engine guide](ExcelOps-OpenXml/README.md) and the [Excel compatibility guide](ExcelOps-OpenXml/COMPATIBILITY.md) for supported operations, differences and examples.

### Import older workbooks into Open XML

These optional importers run on Windows, Linux and macOS without Microsoft Excel. Install the NuGet package that matches your input and the content you need to keep.

- **[CompuMaster.Excel.NpoiApacheEdition](https://www.nuget.org/packages/CompuMaster.Excel.NpoiApacheEdition)** (.NET 8+) imports Excel 97–2003 XLS workbooks with formulas and stored results. [NPOI guide](ExcelOps-NpoiApacheEdition/README.md)
- **[CompuMaster.Excel.ExcelDataReader](https://www.nuget.org/packages/CompuMaster.Excel.ExcelDataReader)** (.NET 8+) extracts stored values from XLS, XLSB and XLSX. [ExcelDataReader guide](ExcelOps-ExcelDataReader/README.md)
- **[CompuMaster.Excel.Cellwright](https://www.nuget.org/packages/CompuMaster.Excel.Cellwright)** (.NET 10+) converts XLS asynchronously, including supported styles and objects. [Cellwright guide](ExcelOps-Cellwright/README.md)

Each importer returns an editable Open XML workbook in memory and a report. Review the report before editing, saving as XLSX or exporting to PDF. See the [XLS import example](#import-an-xls-workbook-and-export-a-pdf).

### Choosing an Excel engine

For binary workbooks, start with the [file format table](#file-format-support-by-engine). The [XLS import comparison](XLS-IMPORT.md) covers 137 Excel round trips and 489 additional XLS files tested on 21 December 2026. It shows where a correct stored value can hide a broken formula.

The table covers editing engines and importers. Check the terms of the specific version you plan to distribute, including [transitive dependencies](XLS-IMPORT.md#package-versions-and-licensing).

| Engine or importer | Pros | Cons | Note on licensing or support | Reference |
|--------|------|------|------------------------------|----------------------|
| Microsoft Excel | Native Excel calculation and file conversion | Requires desktop Excel on Windows for this adapter. [Converting through XLS can change formulas and workbook features.](XLS-IMPORT.md#what-the-round-trip-preserved) | * licensing per user (!)<br/>* NOT recommended/supported for software deployment, for servers or for similar automation <sup>1)</sup> | www.microsoft.com |
| Epplus 5 or higher | + Speed | - no export of chart images<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support  | * Polyform license<br/>* limited community licensing<br/>* commercial licensing available | www.epplussoftware.com |
| EPPlus 4 (upstream) | + Speed | - no export of chart images<br/>- some (seldom-used) calculation functions not implemented<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support<br/>- missing support for parallelization<br/>- limited Linux/MacOS support (because of references to System.Drawing/libgdiplus) | * LGPL; end of life, without manufacturer support<br/>* Suitable for generating files in a trusted environment; avoid parsing untrusted XLSX files because legacy ZIP/XML handling may permit resource-exhaustion (DoS). | www.github.com/JanKallman/EPPlus |
| CompuMaster.EPPlus4 / Free FixCalcs | + Speed<br/>+ calculation-cache workaround <sup>2)</sup> | - inherits many EPPlus 4 feature and platform limitations | * LGPL; maintained fork of an end-of-life codebase<br/>* Configurable ZIP, XML, and encrypted-input limits mitigate resource-exhaustion but do not make arbitrary hostile XLSX files safe to parse. Prefer a supported reader or isolate processing of externally supplied files; see the [FixCalcs security guidance](CM.Data.EpplusFixCalcsEdition/README.md#security-and-untrusted-workbooks). | www.github.com/CompuMasterGmbH/CompuMaster.Excel |
| Spire.Xls | + Speed<br/>+ Charts export (windows platform only) | - calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support | * commercial licensing available | www.e-iceblue.com |
| FreeSpire.Xls | + Speed<br/>+ Charts export (windows platform only) | - Limitations by manufacturer due to free edition<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support | * "free license"<br/>* no official support by manufacturer | www.e-iceblue.com |
| CompuMaster.Excel.ClosedXml | Edit XML workbooks, preserve stored results and export HTML | Binary XLS and XLSB require conversion. Encrypted workbooks are unsupported. | MIT license | [Engine guide](ExcelOps-ClosedXml/README.md) |
| CompuMaster.Excel.OpenXml | + Headless Excel workbook automation on Windows, Linux and macOS<br/>+ Broad Excel formula and workbook compatibility<br/>+ Preserves embedded images and updates supported references<br/>+ Opens and saves password-encrypted Office Agile workbooks | Formula calculation is opt-in. Some integrations require Windows. Binary XLS and XLSB require conversion. | MIT license | [Excel compatibility guide](ExcelOps-OpenXml/COMPATIBILITY.md) |
| CompuMaster.Excel.NpoiApacheEdition (import) | Keeps XLS formulas, array ranges, number formats and merged cells. | Limited styling. Skips chart sheets and omits images, defined names and VBA. | MIT adapter with NPOI 2.7.7 (Apache-2.0). Pinned to a legacy version. | [NPOI conversion policy](XLS-IMPORT.md#npoi-conversion-policy) |
| CompuMaster.Excel.ExcelDataReader (import) | Reads stored values across three formats, including binary XLSB. | Discards formula expressions. Missing results can appear as empty cells. | MIT adapter with ExcelDataReader 3.9.0 (MIT). | [Values-only import](ExcelOps-ExcelDataReader/README.md) |
| CompuMaster.Excel.Cellwright (import) | Converts XLS to XLSX with style and object mapping. Reports conversion and validation issues. | Some formulas and references cannot be converted. Review warnings before saving. | MIT adapter with Cellwright.Xls 0.2.0 (Apache-2.0). | [Cellwright conversion policy](XLS-IMPORT.md#cellwright-conversion-policy) |

PLEASE NOTE:

<sup>1)</sup> A great article on Microsoft Excel for automation, inclusing licensing issues, is available at https://support.microsoft.com/en-us/topic/considerations-for-server-side-automation-of-office-48bcfe93-8a89-47f1-0bce-017433ad79e2

<sup>2)</sup> calculation issue when re-opening in MS Excel: after Excel file has been written to disk, cell formulas are usually calculated and their results are buffered in the saved Excel file. In certain cases, MS Excel is not able to refresh calculated cell values when they depend (indirectly) on other cells which have changed.
  * This issue applies for all 3rd-party engines (as far as I know)
  * Available workaround in MS Excel: enter each single cell manually (and in correct dependency order!) and confirm its formula (and sorry, F9 for full automatic recalculation doesn't work)
  * Available workaround in Epplus 4 special edition (provided within this project, see CompuMaster.Excel.EpplusFreeFixCalcsEdition): Clear all cached values from cells with formulas to enforce MS Excel to recalculate them (without depending of any caches)

#### Formula syntax and evaluation culture by engine

Formula syntax covers function names, argument separators and numeric literals. For portable ExcelOps code, supply invariant formulas such as `SUM(1.5,2)`. The evaluation culture affects operations such as parsing `"1,5"` as a number or formatting a month name. `ExcelDataOperationsOptions.FormulaEvaluationCulture` configures Open XML. The other adapters use their underlying engine's culture behavior.

| Engine | Formula syntax | Locale-sensitive evaluation |
| --- | --- | --- |
| Open XML | Invariant API and workbook syntax. | Sets the culture per workbook and falls back to the opening thread's culture. The guide lists precedence and worked examples. [Open XML culture settings](ExcelOps-OpenXml/COMPATIBILITY.md#choose-a-formula-evaluation-culture-when-opening-workbooks) |
| Microsoft Excel via COM | The adapter writes `Range.Formula`. Excel exposes localized syntax through the separate native `Range.FormulaLocal` property. [Excel FormulaLocal reference](https://learn.microsoft.com/en-us/office/vba/api/excel.range.formulalocal) | Excel uses its language and regional settings. The adapter initializes the decimal and thousands separators from the .NET thread culture at Excel application scope. [Excel regional settings API](https://learn.microsoft.com/en-us/office/vba/api/excel.application.international) / [Adapter source](ExcelOps-MicrosoftExcel/ComWrappers/MsExcelApplicationWrapper.vb) |
| CompuMaster.EPPlus4 / Free FixCalcs | Invariant formula syntax. | Culture handling varies by function. For example, one argument parser tries invariant numbers and then uses the current .NET culture for dates. `TEXT` reads separators from the current culture. [Argument parser](Epplus-FixCalcsEdition/EPPlus/FormulaParsing/Excel/Functions/DoubleArgumentParser.cs) / [TEXT implementation](Epplus-FixCalcsEdition/EPPlus/FormulaParsing/Excel/Functions/Text/Text.cs) |
| EPPlus 8.4 | English function names and commas between arguments. [EPPlus formula calculation](https://epplussoftware.com/docs/formulas-and-filters/formula-calculation/) | EPPlus 8.4 exposes no general evaluation culture in `ExcelCalculationOption`. [EPPlus calculation options](https://epplussoftware.com/docs/api/8.0/OfficeOpenXml.FormulaParsing.ExcelCalculationOption/) |
| Spire.XLS 13.2.4 and FreeSpire.XLS 12.7.0 | Both tested versions evaluated `=SUM(1.5,2)` and returned `#NAME?` for `=SUMME(1,5;2)` with `de-DE`. | Spire has a native `Workbook.CultureInfo` property. In both tested versions, `VALUE("1,5")` returned 15 with `de-DE`. The ExcelOps Spire adapters do not map the common option to the native property. [Spire Workbook.CultureInfo reference](https://www.e-iceblue.com/apireference/net/Spire.XLS/html/d341e801-b15a-f77c-1014-9ec675244cd3.htm) |
| NPOI Apache Edition (import) | Can translate selected German and Italian add-in names when enabled. | Uses BIFF country records or an explicit `SourceFormulaCulture` for translation. [Translation rules](XLS-IMPORT.md#deciding-when-to-translate-a-function-name) |
| ExcelDataReader (import) | Reads stored results only. | No formulas remain to evaluate. |
| Cellwright (import) | Converted formulas may retain localized function names. | Check unresolved names before recalculation. |

Automatic calculation is disabled during import. A stored result can be out of date even if the import succeeds. After conversion, the Open XML rules apply to the returned workbook.

### Asynchronous operations and thread safety

Open XML opens, saves, recalculates and exports PDFs synchronously. Its awaitable HTML file exports render the HTML on the calling thread and write the file asynchronously. For a responsive desktop UI, see [Open XML async support and limitations](ExcelOps-OpenXml/COMPATIBILITY.md#asynchronous-operations).

Open XML synchronizes individual workbook operations. Coordinate sequences such as reading a cell and writing an updated value. EPPlus 4 requires external coordination for all shared workbook access. See [EPPlus 4 known issues](#known-issues).

### PDF export and printing by engine

| Engine | PDF output | Printing |
| --- | --- | --- |
| Open XML | Headless PDF export on Windows, Linux and macOS. Write a worksheet, chart sheet, ordered selection or workbook to a file or stream. | Print-ready PDF using saved worksheet layout. |
| NPOI Apache Edition, ExcelDataReader and Cellwright (import) | Call `result.Workbook.ExportWorkbookToPdf(...)` after import. Open XML renders the converted workbook. | Check the imported layout and stored values before printing. |
| Microsoft Excel | Native workbook, worksheet and chart-sheet PDF files on Windows with Excel installed. | Windows printer and driver-managed print-to-file. |
| FreeSpire.XLS and Spire.XLS | Workbook and worksheet PDF files subject to the edition's conversion limits. | Windows printer and driver-managed print-to-file. |
| EPPlus engines | PDF export unavailable through ExcelOps. | ExcelOps printer output unavailable. |

Installed fonts can affect line and page breaks. See the [Open XML PDF guide](ExcelOps-OpenXml/pdf-export.md) for examples, runtime requirements and layout limits.

### Custom workbook document properties

Use the shared `ExcelDataOperationsBase` API to read property values and write strings in XLSX files.

```csharp
var names = workbook.GetCustomPropertyNames();
var culture = (string?)workbook.GetCustomPropertyValue("Sample.Culture");
workbook.SetCustomPropertyValue("Sample.Culture", "");
```

A missing property returns `null`. A stored empty string returns `""`. Property names are matched without regard to case. Updates preserve unrelated properties and their stored types. The Microsoft Excel adapter accepts strings up to 255 characters per property. Use a package-based engine when longer values are required. [Microsoft Excel custom document properties](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.customdocumentproperties)

### Common helper libraries

  * **[CompuMaster.Excel.OpenXml.Import](https://www.nuget.org/packages/CompuMaster.Excel.OpenXml.Import)** (.NET 8+)
    * All three importers install this dependency automatically. Its [shared result and report](ExcelOps-OpenXml-Import/README.md) provide the workbook, cell and formula counts, and conversion warnings.

  * **CompuMaster.EPPlus4** 
    * a fork of Epplus 4.5 with LGPL license, providing features to clear calculation caches which might lead to wrong calculation cache reset behavioiur in MS Excel (MS Excel doesn't recalculate all required cells)
    * Supports .NET Framework 4.8 + .NET 6 or higher
    * Feature support for checkup if cell requires recalculation: https://github.com/EPPlusSoftware/EPPlus/issues/113
    * Correct refreshing of indirect cell references by resetting all calculation caches (enforces MS Excel to recalculate all cells)
  * **CompuMaster.Excel.Tools.MicrosoftAndEpplus**
    * Provide workarounds for some well-known issues in some of the alternative Excel engines
  * **CompuMaster.Excel.MsExcelComInterop**
    * Allow COM interop at clients without using Microsoft.Office.Excel.Interop assemblies for light-weight deployments of applications to customers/clients, regardless of the installed version of Microsoft Office
    * Limitation: supports only a very tiny, but often-used feature set, e.g. print, export to PDF, run VBA code

## Special CompuMaster Edition

`CompuMaster.EPPlus4` is this repository's maintained fork of EPPlus 4.5.3.3. See the [package README](Epplus-FixCalcsEdition/EPPlus/README.md) for the complete CompuMaster feature list and package notes.

### Added Features

* Resets internal calculation caches so Microsoft Excel recalculates dependent formulas when reopening a workbook.
* Fixes internal races in cell storage, style updates, and calculation/lifetime coordination; general multithreaded workbook access remains unsupported.
* Uses zero-based worksheet indexing by default on every target framework; the existing compatibility setting can switch to one-based indexing.

### Security Features

* Uses `System.IO.Compression.ZipArchive` for XLSX packaging, with compatibility handling for older encrypted workbooks.
* Limits ZIP/XML expansion and encrypted-input work when loading XLSX files; callers can adjust the defaults for trusted files.

These limits do not make arbitrary untrusted workbooks safe to parse. See the [security guidance](CM.Data.EpplusFixCalcsEdition/README.md#security-and-untrusted-workbooks).

## Known Issues

**Warning: Epplus4 (including its fork CompuMaster.EPPlus4) is not thread-safe. Multithreaded use of the library is not supported. Concurrent access can cause exceptions and incorrect or lost cell values without an exception.**

Use each `ExcelPackage` in one thread throughout its lifetime, including access to its workbook, worksheets and ranges, formula calculation, saving, and disposal. This follows [Jan Källman's recommendation to avoid multiple threads on a single workbook](https://github.com/EPPlusSoftware/EPPlus/issues/894#issuecomment-1578082491). Different worksheets in one package are not independent concurrency boundaries. If a package must be shared, serialize all access with one stable external lock per package/workbook, including complete select/read/modify/write sequences; locks per worksheet or cell are insufficient.

The CompuMaster edition fixes the reproduced internal races in cell-store growth and access, workbook-wide style updates, and concurrent formula calculations. Calculation, parser-manager operations, saving, and disposal now share a package-local monitor. Regression tests cover these cases and independently owned packages. These internal fixes do not establish general thread safety or replace caller coordination. See [issue #26](https://github.com/CompuMasterGmbH/CompuMaster.Excel/issues/26) for the original failures, implementation scope, and remaining investigation items.

The following known limitations remain:

1. **A shared, cached `ExcelRange` can target the wrong cell.** Its indexers change the range object's address and return the same object. Another thread can change that address between selection and use. This behavior is retained for compatibility; do not share cached range objects between threads.
2. **Compound operations and arbitrary concurrent workbook access remain unsupported.** Internal cell-store locks do not make selection followed by reading/writing atomic, provide snapshot cell enumeration, or coordinate every cell/structure change with calculation, saving, loading, or disposal. Concurrent edits can still invalidate a traversal or produce inconsistent output. Coordinate complete operations externally, including reads; direct XML/collection mutation and copying styles between workbooks also require caller coordination.
3. **Callbacks must not reenter workbook services during calculation.** Custom functions and loggers run while the package monitor is held. Recursively calculating/parsing, saving, or disposing the same package can interfere with active parser state or workbook lifetime. Waiting for another thread that needs the same package can deadlock. The monitor permits internal nested calls but does not make such callback behavior supported.
4. **Some stream copies are globally serialized.** The inherited `CopyStream` lock can limit throughput even for independent packages. It does not make sharing a stream safe; each package must own its stream exclusively.

Use separately owned packages and streams for parallel jobs, with one thread accessing each package at a time. The independent-package regression tests cover selected operations, not every feature. Other lazy initialization paths, the shared `RAND()` seed, and publicly mutable operator/validation objects still require investigation; these code observations are not all demonstrated runtime defects.

## Embedded worksheet pictures and charts in HTML

Open XML can include worksheet pictures and rendered charts in the shared HTML export. Select their output modes independently and use `ExportChartSheets` for standalone chart sheets. The [HTML media guide](ExcelOps-OpenXml/html-export-media.md) covers each engine, examples, limits, and the behavior of file and in-memory exports.

## Reviewing HTML export tests

Local test runs retain their usual browser behavior. The ExcelOps smoke tests open their generated HTML files, while the standalone Spire export tests leave them on disk. CI never launches a browser.

Set `COMPUMASTER_EXCEL_HTML_VISUAL_TESTS` to `off` to leave all exports on disk without opening them. When a change could affect the rendered HTML and you want to inspect specific exports, set the value to a comma-separated list of exact NUnit method names or full test names. A full name can select a single engine's test. HTML generation and automated checks still run in either mode.

```powershell
dotnet test ExcelOpsTest/TestExcelOps.vbproj -f net8.0 --environment COMPUMASTER_EXCEL_HTML_VISUAL_TESTS=off
dotnet test ExcelOpsTest/TestExcelOps.vbproj -f net8.0 --filter FullyQualifiedName~HtmlExportWorksheetGrunddatenV19 --environment COMPUMASTER_EXCEL_HTML_VISUAL_TESTS=HtmlExportWorksheetGrunddatenV19
```

## Licensing

  * Please see license type for every sub project within its directory
  * Pay attention to required licensing of the 3rd party components (commercial vs. community licensing, user licensing, etc.)

## Examples

### Import an XLS workbook and export a PDF

Install `CompuMaster.Excel.NpoiApacheEdition` on .NET 8 or later. This example stops on formula warnings and uses the stored results for PDF export. Check the report for layout changes as well.

```csharp
using System;
using System.IO;
using CompuMaster.Excel.ExcelOps;

using var result = NpoiWorkbookImporter.ImportWorkbook("input.xls");
foreach (var issue in result.Report.Issues)
    Console.WriteLine($"{issue.Kind} {issue.SheetName} {issue.Address} {issue.Message}");

if (result.Report.HasFormulaWarnings)
    throw new InvalidDataException("Review the imported formulas before exporting.");

result.Workbook.ExportWorkbookToPdf("report.pdf");
```

See the [XLSX save example and alternative importers](XLS-IMPORT.md#import-and-review) for the other conversion paths.


### HTML export resource limits

Open XML, EPPlus 4 FixCalcs, EPPlus Polyform, and ClosedXML apply these defaults to a worksheet or workbook HTML export.

| Limit | Default |
| --- | ---: |
| Grid positions per exported worksheet | 100,000 |
| Combined grid positions per export | 500,000 |
| Ordinary HTML in UTF-16 code units | 24,000,000 |

The grid is the exported rectangle after applying the range options. Its size includes blanks and positions covered by merged cells. The ordinary HTML limit includes markup and escaped text. Inline data URLs and other media have [separate limits](ExcelOps-OpenXml/html-export-media.md#resource-limits). An export exceeding a limit throws `HtmlExportLimitExceededException` before creating or replacing a destination file. The exception supplies the limit name, the configured limit and the amount reached when it stopped the export.

Supply `ResourceLimits` on the export options to give a larger trusted export more room. This example raises the worksheet limit and uses the defaults for the other limits.

```csharp
using CompuMaster.Excel.ExcelOps;

var options = new HtmlWorkbookExportOptions
{
    ResourceLimits = new HtmlExportResourceLimits(maxWorksheetCells: 200_000)
};
workbook.ExportWorkbookToHtml("report.html", options);
```

`HtmlSheetExportOptions` accepts the same setting for a single worksheet. Custom renderers that override the legacy HTML renderer hook continue to use that hook. Implement budgeted rendering to accept explicit limits.

### Missing formula results in HTML

The EPPlus, Open XML, and ClosedXML exporters read stored formula results by default. A formula in the exported area without a result raises `MissingCalculatedCellValueException`, with the position and formula. Set `HtmlSheetExportOptions.MissingFormulaResultText` to plain text such as `"#Value?"`, or set it to `""` to explicitly leave the cell blank. The exporter HTML-encodes the replacement text. A computed empty string, zero, false, or an Excel error is a stored result.

Use `HasMissingCachedFormulaResult` to inspect a cell without calculating it. For direct cell reads, the overloads that accept `FormulaCalculationMode` require an explicit choice. `UseCachedValueOnly` reads the cache. `CalculateIfMissing` asks the engine to calculate a missing result, subject to its calculation capabilities. The earlier `LookupCellValue` and `LookupCellValueAsObject` signatures remain available to compiled callers. Recompile with the overload that takes `FormulaCalculationMode`, using `EngineDefault` to retain the engine's earlier lookup behavior. This migration mode also works with engines that do not expose a separate formula cache.

For HTML, use `UseCachedValueOnly` or `CalculateIfMissing`. Supply an empty replacement string to retain the previous blank rendering. Calculation exceptions remain visible.

### Epplus 4 (LGPL) 

<details>
<summary>Quick-Start: Create a workbook and put some values and formulas, then output the result to console</summary>

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Create a workbook and put some values and formulas
ExcelDataOperationsBase workbook = new EpplusFreeExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
FirstSheetName = workbook.SheetNames()[0];
workbook.WriteCellValue<int>(FirstSheetName, 0, 0, 123);
workbook.WriteCellValue<double>(new ExcelCell(FirstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123);
workbook.WriteCellFormula(FirstSheetName, 0, 2, @"SUM(A1:B1)", true);

//Output table with formulas or alternatively with formatted cell value
formulasOrValues = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText);
System.Console.WriteLine(formulasOrValues.ToUIExcelTable());

//Output table with calculated or static values
values = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues);
System.Console.WriteLine(values.ToUIExcelTable());
```

leads to following output

```text
# |A  |B      |C
--+---+-------+-----------
1 |123|456,123|=SUM(A1:B1)

# |A  |B      |C
--+---+-------+-------
1 |123|456,123|579,123
```
</details>

### Epplus (Polyform license edition) 

<details>
<summary>Quick-Start: Create a workbook and put some values and formulas, then output the result to console</summary>

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Assign required license context for Epplus component
EpplusPolyformExcelDataOperations.LicenseContext = new EpplusPolyformExcelDataOperations.EpplusLicenseActivator(OfficeOpenXml.EPPlusLicenseType.NonCommercialPersonal, "Your Name");

//Create a workbook and put some values and formulas
workbook = new EpplusPolyformExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
FirstSheetName = workbook.SheetNames()[0];
workbook.WriteCellValue<int>(FirstSheetName, 0, 0, 123);
workbook.WriteCellValue<double>(new ExcelCell(FirstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123);
workbook.WriteCellFormula(FirstSheetName, 0, 2, @"SUM(A1:B1)", true);

//Output table with formulas or alternatively with formatted cell value
formulasOrValues = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText);
System.Console.WriteLine(formulasOrValues.ToUIExcelTable());

//Output table with calculated or static values
values = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues);
System.Console.WriteLine(values.ToUIExcelTable());
```

leads to following output

```text
# |A  |B      |C
--+---+-------+-----------
1 |123|456,123|=SUM(A1:B1)

# |A  |B      |C
--+---+-------+-------
1 |123|456,123|579,123
```
</details>

### FreeSpire.Xls

<details>
<summary>Quick-Start: Create a workbook and put some values and formulas, then output the result to console</summary>

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Create a workbook and put some values and formulas
workbook = new FreeSpireXlsDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
FirstSheetName = workbook.SheetNames()[0];
workbook.WriteCellValue<int>(FirstSheetName, 0, 0, 123);
workbook.WriteCellValue<double>(new ExcelCell(FirstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123);
workbook.WriteCellFormula(FirstSheetName, 0, 2, @"SUM(A1:B1)", true);

//Output table with formulas or alternatively with formatted cell value
formulasOrValues = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText);
System.Console.WriteLine(formulasOrValues.ToUIExcelTable());

//Output table with calculated or static values
values = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues);
System.Console.WriteLine(values.ToUIExcelTable());
```

leads to following output

```text
# |A  |B      |C
--+---+-------+-----------
1 |123|456,123|=SUM(A1:B1)

# |A  |B      |C
--+---+-------+-------
1 |123|456,123|579,123
```
</details>

### Microsoft Excel (via COM interop)

<details>
<summary>Quick-Start: Create a workbook and put some values and formulas, then output the result to console</summary>

```C#
using CompuMaster.Excel.ExcelOps;

string FirstSheetName;
TextTable formulasOrValues;
TextTable values;

//Create a workbook and put some values and formulas
workbook = new MsExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile, new ExcelDataOperationsOptions());
FirstSheetName = workbook.SheetNames()[0];
workbook.WriteCellValue<int>(FirstSheetName, 0, 0, 123);
workbook.WriteCellValue<double>(new ExcelCell(FirstSheetName, "B1", ExcelCell.ValueTypes.All), 456.123);
workbook.WriteCellFormula(FirstSheetName, 0, 2, @"SUM(A1:B1)", true);

//Output table with formulas or alternatively with formatted cell value
formulasOrValues = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.FormulaOrFormattedText);
System.Console.WriteLine(formulasOrValues.ToUIExcelTable());

//Output table with calculated or static values
values = workbook.SheetContentMatrix(FirstSheetName, ExcelDataOperationsBase.MatrixContent.StaticOrCalculatedValues);
System.Console.WriteLine(values.ToUIExcelTable());
```

leads to following output

```text
# |A  |B      |C
--+---+-------+-----------
1 |123|456,123|=SUM(A1:B1)

# |A  |B      |C
--+---+-------+-------
1 |123|456,123|579,123
```
</details>

## File format support by engine

Opening a file and preserving its contents during conversion are separate requirements. See the [XLS import comparison](XLS-IMPORT.md) for measured differences in values, formulas, merged ranges and sheet types. Choose an importer to convert a workbook in memory or an editing engine to open the original file directly.

### Import into Open XML

All three importers accept paths and streams with optional [opening passwords](XLS-IMPORT.md#opening-passwords). The imported workbook starts without encryption. A dash means the importer does not offer that input format.

| Importer | `.xls` | `.xlsb` | `.xlsx` | Entry point |
| --- | --- | --- | --- | --- |
| NPOI Apache Edition | BIFF8, including formulas | — | — | `NpoiWorkbookImporter.ImportWorkbook` |
| ExcelDataReader | Stored values | Stored values | Stored values | `ExcelDataReaderWorkbookImporter.ImportValues` or `ImportValuesWithPassword` |
| Cellwright | Conversion to XLSX, including supported formulas | — | — | `CellwrightWorkbookImporter.ImportWorkbookAsync` |

### Open directly with an editing engine

**Supported** means the engine opens the file directly. **Import only** means the [importer](#import-into-open-xml) converts it into a separate, editable Open XML workbook. All three importers use [CompuMaster.Excel.OpenXml.Import](ExcelOps-OpenXml-Import/README.md).

The table describes opening the sample [workbooks](ExcelOpsTest/test_data) by **file path**. The protected files use the opening password `test`. The importers preserve the original exception in `InnerException` when they identify a missing or incorrect opening password. See [library support](#password-support-in-the-underlying-libraries) below.

| Engine or importer | `.xlsx` without password | `.xlsx` with missing/wrong password | `.xlsx` with correct password | `.xls` without password | `.xls` with missing/wrong password | `.xls` with correct password | `.xlsb` without password | `.xlsb` with missing/wrong password | `.xlsb` with correct password |
|---|---|---|---|---|---|---|---|---|---|
| [Microsoft Excel](ExcelOps-MicrosoftExcel/README.md) | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported |
| [EPPlus 4 / Free FixCalcs](ExcelOps-EpplusFreeFixCalcsEdition/README.md) | Supported | `FilePasswordProtectedMismatchException` | Supported | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsbFileNotSupportedException` | `FilePasswordProtectedMismatchException` | `BinaryXlsbFileNotSupportedException` |
| [EPPlus Polyform](ExcelOps-EpplusPolyform/README.md) | Supported | `FilePasswordProtectedMismatchException` | Supported | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsbFileNotSupportedException` | `FilePasswordProtectedMismatchException` | `BinaryXlsbFileNotSupportedException` |
| [Spire.Xls](ExcelOps-SpireXls/README.md) | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported |
| [FreeSpire.Xls](ExcelOps-FreeSpireXls/README.md) | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported | Supported | `FilePasswordProtectedMismatchException` | Supported |
| [CompuMaster.Excel.OpenXml](ExcelOps-OpenXml/README.md) | Supported | `FilePasswordProtectedMismatchException` | [Supported encryption formats](ExcelOps-OpenXml/COMPATIBILITY.md#password-encrypted-workbooks) | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsFileNotSupportedException` | `BinaryXlsbFileNotSupportedException` | `BinaryXlsbFileNotSupportedException` | `BinaryXlsbFileNotSupportedException` |
| [CompuMaster.Excel.ClosedXml](ExcelOps-ClosedXml/README.md) | Supported | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` | `NotSupportedException` |
| [CompuMaster.Excel.NpoiApacheEdition](ExcelOps-NpoiApacheEdition/README.md) | `OfficeXmlFileException` | XLS only | XLS only | **Import only** (BIFF8 with formulas) | `FilePasswordProtectedMismatchException` | **Import only** (BIFF8 with formulas) | `OfficeXmlFileException` | XLS only | XLS only |
| [CompuMaster.Excel.ExcelDataReader](ExcelOps-ExcelDataReader/README.md) | **Import only** (values) | `FilePasswordProtectedMismatchException` | **Import only** (values) | **Import only** (values) | `FilePasswordProtectedMismatchException` | **Import only** (values) | **Import only** (values) | `FilePasswordProtectedMismatchException` | **Import only** (values) |
| [CompuMaster.Excel.Cellwright](ExcelOps-Cellwright/README.md) | `XlsFormatException` | XLS only | XLS only | **Import only** (supported formulas and styles) | `FilePasswordProtectedMismatchException` | **Import only** (supported formulas and styles) | `XlsFormatException` | XLS only | XLS only |

**XLS only** means the adapter has no reader for that format. On the encrypted XLSB and XLSX samples, NPOI reports `EncryptedDocumentException` and Cellwright reports `XlsFormatException` when called without a password. Both exceptions can also indicate a different problem. Do not treat either type alone as proof of a wrong password.

### Password support in the underlying libraries

On 22 December 2026 we tested the libraries directly on Windows with .NET 10. Each successful read with the correct password returned `OK` in A1. These results cover the sample files only. The adapters expose a subset of the library features listed here.

| Library and entry point | Protected XLS | Protected XLSB | Protected XLSX |
|---|---|---|---|
| NPOI 2.7.7 · `WorkbookFactory.Create(stream, password)` | Read | `XLSBUnsupportedException` | Read |
| ExcelDataReader 3.9.0 · `ExcelReaderConfiguration.Password` | Read | Read | Read |
| Cellwright.Xls 0.2.0 · `Spreadsheet.LoadAsync` with `XlsLoadOptions.Password` | Read | Read | Read |

The NPOI adapter uses `HSSFWorkbook` and the Cellwright adapter uses `XlsWorkbook.LoadAsync`. Both target legacy XLS. For supported encrypted XLSX files, use [Open XML with `PasswordForOpening`](ExcelOps-OpenXml/COMPATIBILITY.md#password-encrypted-workbooks).
