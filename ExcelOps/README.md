# CompuMaster.Excel.ExcelOps

A common API for several libraries to access and edit Excel files

## Why this project?

* Provides the common API for all following Excel engines
* Sometimes there is the need to switch the Excel engine under the hood, because the standard MS Excel engine (via COM interop) is too slow for many operations.
* Depending on your custom project or developer license, you might want/require to use a specific alternative Excel engine
* Allow parallel use of several Excel engines in your project
    * at least for some work items, you need Excel engine A, while for some other work item you need Excel engine B because of its feature set, bugs, etc.
    * allow step-by-step-migrations instead of one big migration task

### One common API for several Excel engines

  * **CompuMaster.Excel.MicrosoftExcel**
    * Use Microsoft.Office.Interop.Excel v15 (MS Office 2013) or higher, for solutions targetting .NET Framework 4.8 or .NET 6 or higher
  * **CompuMaster.Excel.EpplusFreeFixCalcsEdition** 
    * Use Epplus 4.5 with LGPL license for solutions targetting .NET Framework 4.8 or .NET 6 or higher
  * **CompuMaster.Excel.EpplusPolyformEdition**
    * Use latest Epplus with Epplus Software's polyform license for solutions targetting .NET Framework 4.8 or .NET 6 or higher
  * **CompuMaster.Excel.FreeSpireXls**
    * Use FreeSpire.Xls for solutions targetting .NET Framework 4.8 or .NET 6 or higher

  * **CompuMaster.Excel.ClosedXml**
    * Edit Excel workbooks and export HTML with ClosedXML. See the [engine guide](../ExcelOps-ClosedXml/README.md).
  * **CompuMaster.Excel.OpenXml**
    * Use the Open XML SDK to edit and save copies of XLSX templates on Windows and Linux. See the [engine guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/tree/main/ExcelOps-OpenXml) for supported operations and a sample.

### Choosing an Excel engine

For binary workbooks, start with the [file format table](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/README.md#file-format-support-by-engine). The [XLS import comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md) covers 137 Excel round trips and 489 additional XLS files tested on 21 December 2026. It shows where a correct stored value can hide a broken formula.

Use `CompuMaster.Excel.NpoiApacheEdition` for XLS formulas with optional German and Italian name translation or `CompuMaster.Excel.ExcelDataReader` for stored values on .NET 8 or later. On .NET 10, `CompuMaster.Excel.Cellwright` provides a separate XLS conversion path. All three expose an editable Open XML workbook and an import report.

The table below gives an overview of the available engines. Check the terms of the specific version you plan to distribute.

| Engine | Pros | Cons | Note on licensing or support | Manufacturer website |
|--------|------|------|------------------------------|----------------------|
| Microsoft Excel | Native Excel calculation and file conversion | Requires desktop Excel on Windows for this adapter. [Converting through XLS can change formulas and workbook features.](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/XLS-IMPORT.md#what-the-round-trip-preserved) | * licensing per user (!)<br/>* NOT recommended/supported for software deployment, for servers or for similar automation <sup>1)</sup> | www.microsoft.com |
| Epplus 5 or higher | + Speed | - no export of chart images<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support  | * Polyform license<br/>* limited community licensing<br/>* commercial licensing available | www.epplussoftware.com |
| Epplus 4 | + Speed | - no export of chart images<br/>- some (seldom-used) calculation functions not implemented<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup>, but workaround AVAILABLE (in this project's fork)<br/>- limited VBA/macro support | * LGPL<br/>* "free license"<br/>* no manufacturer support (end of life) | www.github.com/JanKallman/EPPlus |
| Spire.Xls | + Speed<br/>+ Charts export (windows platform only) | - calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support | * commercial licensing available | www.e-iceblue.com |
| FreeSpire.Xls | + Speed<br/>+ Charts export (windows platform only) | - Limitations by manufacturer due to free edition<br/>- calculation issue when re-opening in MS Excel <sup>2)</sup><br/>- limited VBA/macro support | * "free license"<br/>* no official support by manufacturer | www.e-iceblue.com |
| CompuMaster.Excel.ClosedXml | Edit XML workbooks, preserve stored results and export HTML | Binary XLS and XLSB require conversion. Encrypted workbooks are unsupported. | MIT license | [Engine guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-ClosedXml/README.md) |
| CompuMaster.Excel.OpenXml | Headless XML workbook editing and structural edits with reference updates | Formula calculation is opt-in. Binary XLS and XLSB require conversion. | MIT license | [Excel compatibility guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/COMPATIBILITY.md) |

PLEASE NOTE:

<sup>1)</sup> A great article on Microsoft Excel for automation, inclusing licensing issues, is available at https://support.microsoft.com/en-us/topic/considerations-for-server-side-automation-of-office-48bcfe93-8a89-47f1-0bce-017433ad79e2

<sup>2)</sup> calculation issue when re-opening in MS Excel: after Excel file has been written to disk, cell formulas are usually calculated and their results are buffered in the saved Excel file. In certain cases, MS Excel is not able to refresh calculated cell values when they depend (indirectly) on other cells which have changed.
  * This issue applies for all 3rd-party engines (as far as I know)
  * Available workaround in MS Excel: enter each single cell manually (and in correct dependency order!) and confirm its formula (and sorry, F9 for full automatic recalculation doesn't work)
  * Available workaorund in Epplus 4 special edition (provided within this project, see CompuMaster.Excel.EpplusFreeFixCalcsEdition): Clear all cached values from cells with formulas to enforce MS Excel to recalculate them (without depending of any caches)

## Formula syntax and evaluation culture

Use invariant syntax when writing workbook formulas. For rules and examples for locale-sensitive evaluation, see the [engine culture comparison](https://github.com/CompuMasterGmbH/CompuMaster.Excel#formula-syntax-and-evaluation-culture-by-engine) and the [Open XML compatibility guide](https://github.com/CompuMasterGmbH/CompuMaster.Excel/blob/main/ExcelOps-OpenXml/COMPATIBILITY.md#choose-a-formula-evaluation-culture-when-opening-workbooks).

## Updating references during structural edits

When inserting or removing rows, columns, or cells, the EPPlus and Spire adapters
check the workbook for known Excel compatibility issues before applying the edit.
Depending on the engine, these can involve merged cells, worksheet-scoped names,
Excel tables, or links to other workbooks. The check throws a `StructuralReferenceCompatibilityException` (a `NotSupportedException`) that explains the
limitation. It covers known cases and does not certify Excel parity for all workbooks.

Set `AllowKnownStructuralReferenceDifferences = True` on the
`ExcelDataOperationsOptions` passed to the engine constructor to run the existing
implementation in those cases. The option defaults to `False`. The engine still
enforces its supported `updateFormulasAndReferences` modes and operations.
The Microsoft Excel and Open XML engines keep their existing behavior.

EPPlus Polyform supports `AddCells` and `RemoveCells` with
`updateFormulasAndReferences := True`. The two insertion directions are down
and right. The two removal directions are up and left. A partial shift that
intersects an Excel table is rejected by default because EPPlus can leave the
filter range outdated. For example, shifting cells down inside `B3:D7`
can expand the table to `B3:D8` while the filter still ends at `D6`.
EPPlus 4 FixCalcs rejects nonempty partial cell shifts. Both EPPlus adapters
treat a selection with zero rows or columns as a no-op.

## Licensing

  * Please see license file in project directory
  * Pay attention to required licensing of the 3rd party components (commercial vs. community licensing, user licensing, etc.)

## Examples

### HTML table header migration

BREAKING CHANGE: `CompuMaster.Excel.ExcelOps` marks
`HtmlSheetExportOptions.ConsiderRowIndexesAsTableHeader` as obsolete with a compiler
error because it used one-based Excel row numbers despite its name. Replace it with
`TableHeaderRowIndexes` and subtract 1 from each previous value: `{1}` becomes `{0}`.
Indexes refer to absolute worksheet rows, not positions within the exported range.
Both `CompuMaster.Excel.EpplusFreeFixCalcsEdition` and
`CompuMaster.Excel.EpplusPolyformEdition` use the new zero-based setting.
Previously compiled applications retain the legacy one-based behavior. Configuring
both old and new settings is rejected instead of silently choosing one.

### HTML ranges and asynchronous exports

`CompuMaster.Excel.EpplusFreeFixCalcsEdition` and
`CompuMaster.Excel.EpplusPolyformEdition` apply `FirstRowIndex`, `LastRowIndex`,
`FirstColumnIndex`, and `LastColumnIndex` as inclusive zero-based worksheet bounds.
The output is their intersection with the used range, including merged extents.
Unset end bounds use the last used row/column. Invalid bounds are rejected.
A partially intersected merged range is rejected with its address; fully included
merged cells retain their spans, and fully excluded merged cells are ignored.

BREAKING CHANGE: These EPPlus providers previously ignored the range options.
Existing applications that set bounds now receive the requested range or a clear
exception, not the entire used range. Empty worksheets and selections now use
`EffectiveHtmlForEmptySheet()`: `Nothing` selects `-/-`, an empty string suppresses
the placeholder, and callers can supply localized HTML.

`CompuMaster.Excel.ExcelOps` provides awaitable `ExportSheetToHtmlFileAsync` and
`ExportWorkbookToHtmlFileAsync` methods on .NET Framework 4.8 and .NET 6 or later.
HTML generation remains synchronous; file writing is asynchronous. Awaiting the
returned task observes rendering/write failures and completes after the file is
closed. The new task-based methods default to the same full-document output as
the synchronous methods.

Worksheet builder, synchronous file, and task-based file exports accept
`HtmlDocumentExportParts.FullHtmlDocument`, `ContentOnly` (section and configured
title), or `TableOnly` (engine content or empty placeholder without wrappers).
Legacy `ExportSheetToHtmlAsync` and `ExportWorkbookToHtmlAsync` methods remain as
obsolete, editor-hidden wrappers. The former retains table-only output; choose
`TableOnly` explicitly when migrating it to `ExportSheetToHtmlFileAsync`.

EPPlus, Open XML, and ClosedXML support the shared worksheet and workbook HTML export API.
Microsoft Excel Interop, FreeSpire.XLS, and Spire.XLS report `NotSupportedException`
with the engine name before changing the output. Await the task-based file
methods to observe the same exception. On Windows, Spire's engine-specific
`SaveToHtml` and `SaveWorksheetToHtml` methods remain available.


The [shared HTML media guide](../ExcelOps-OpenXml/html-export-media.md) compares the engine defaults, supported output modes, and separate asset handling.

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

